VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form INVOICEPRN 
   Caption         =   "Invoice  Printing"
   ClientHeight    =   7200
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9615
   LinkTopic       =   "Form6"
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
      Height          =   3810
      Left            =   1800
      TabIndex        =   3
      Top             =   1860
      Width           =   5910
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   375
         Left            =   2460
         TabIndex        =   17
         Top             =   720
         Visible         =   0   'False
         Width           =   2520
         _ExtentX        =   4445
         _ExtentY        =   661
         _Version        =   393216
         Format          =   221315073
         CurrentDate     =   45262
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&GST Crystal"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2520
         TabIndex        =   8
         Top             =   3210
         Width           =   1425
      End
      Begin VB.CommandButton Cmd_Ok 
         Caption         =   "&Report"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   660
         TabIndex        =   1
         Top             =   3210
         Width           =   1545
      End
      Begin VB.CommandButton Cmd_Exit 
         Cancel          =   -1  'True
         Caption         =   "&Exit"
         CausesValidation=   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4200
         TabIndex        =   2
         Top             =   3210
         Width           =   1185
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Height          =   360
         Left            =   2460
         TabIndex        =   0
         Top             =   1860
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
         Left            =   2460
         TabIndex        =   7
         Top             =   1260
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
      Begin MSDataListLib.DataCombo DataCombo3 
         Height          =   360
         Left            =   2460
         TabIndex        =   14
         Top             =   2460
         Visible         =   0   'False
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
      Begin VB.Label Label5 
         Caption         =   "Date "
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
         Left            =   840
         TabIndex        =   16
         Top             =   720
         Visible         =   0   'False
         Width           =   1305
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "To Invoice "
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
         Left            =   840
         TabIndex        =   15
         Top             =   2480
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.Label Label2 
         Caption         =   "Inv. Type"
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
         Left            =   840
         TabIndex        =   6
         Top             =   1290
         Width           =   1305
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Inv. No."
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
         Left            =   840
         TabIndex        =   5
         Top             =   1880
         Width           =   810
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "Scrap Invoice "
         DataField       =   "&H8000000D&"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   390
         Left            =   15
         TabIndex        =   4
         Top             =   75
         Width           =   5865
      End
      Begin VB.Line Line1 
         X1              =   45
         X2              =   5895
         Y1              =   3075
         Y2              =   3075
      End
   End
   Begin TabDlg.SSTab SSTab4 
      Height          =   4095
      Left            =   8640
      TabIndex        =   9
      Top             =   720
      Visible         =   0   'False
      Width           =   3135
      _ExtentX        =   5530
      _ExtentY        =   7223
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      TabCaption(0)   =   "Tab 0"
      TabPicture(0)   =   "INVOICEPRN.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Command2"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frame11"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      Begin VB.Frame Frame11 
         Caption         =   "Print Type"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3855
         Left            =   120
         TabIndex        =   11
         Top             =   120
         Width           =   2895
         Begin VB.CommandButton Command3 
            Caption         =   "&Ok"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   300
            TabIndex        =   13
            Top             =   3360
            Width           =   1095
         End
         Begin VB.ListBox List1 
            Height          =   2535
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   12
            Top             =   240
            Width           =   2655
         End
      End
      Begin VB.CommandButton Command2 
         Caption         =   "&CANCEL"
         Height          =   375
         Left            =   1575
         TabIndex        =   10
         Top             =   3480
         Width           =   1095
      End
   End
End
Attribute VB_Name = "INVOICEPRN"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DB As Connection
Dim a As Integer
Dim LINECOUNT As Integer
Dim Rs As Recordset

'Private Declare Sub GenerateBMP _
'                Lib "quricol32.dll" _
'                Alias "GenerateBMPW" ( _
'                ByVal FileName As Long, _
'                ByVal Text As Long, _
'                ByVal Margin As Long, _
'                ByVal Size As Long, _
'                ByVal Level As TErrorCorretion)


Private Sub Cmd_Exit_Click()
Unload Me
End Sub

Private Sub Cmd_Ok_Click()
On Error GoTo Cmd_Ok_Click_Error

    Screen.MousePointer = 11
If Repindex = 100 Then
    Dim HeadStr As String
    Set DB = New Connection
    DB.Open connectstring
    Set rep = New Report.ReportView
    a = FreeFile
    pg = 1
    co = 0
    LINECOUNT = 0
    Close
    'Open "c:\balerep.txt" For Output As #a
    Open KALFOLDERDATA & "\balerep.TXT" For Output As #a
    Print #a, Chr(18)
    Print #a,
    Print #a,
    Call INVOICEHeader(CStr(pg), CStr(co), CStr(DataCombo1.Text), CStr(DataCombo1.Text), a)
    LINECOUNT = 8
    Set invrs = New Recordset
    invrs.Open "SELECT A.SLCODE,isnull(VEhIcLENO,'') vehicle_no,invono inv_no,slname,invDt as pdate,ADD1,ADD2,ADD3,pin,isnull(TNGST,'')TNGST,TNGSTDT,isnull(CGST,'') AS CGST,CGSTDT,isnull(CITY,'PINCODE')CITY,isnull(PIN,'')PIN,LESS_DUTY FROM FA_SLMAS A,IG_wINVHD B WHERE A.SLCODE=B.party_CODE and B.invono='" & DataCombo1.Text & "' and inv_type='" & DataCombo2.Text & "' and divcode='" & divcode & "'  ", DB, adOpenStatic
    If invrs.BOF Then
        MsgBox "No records found for this month", vbInformation, head
        Close #f
        Screen.MousePointer = 0
        Exit Sub
    End If
    Print #a, Space(1) + Chr(14) & CENTRE("INVOICE", 42, " ") & Chr(18)
    Print #a, Space(5); "Scrap Bill No :"; Padr((Right(invrs("inv_no"), 6)) & "/" & Year(yfdate) & " - " & Year(yldate), 25, " ");
    Print #a, Space(26); "Date  :" & Padr(Format(invrs("Pdate"), "DD-MM-YYYY"), 10, " ")
    Print #a, Space(5); String(84, "-")
    Print #a, Space(5); "M/s. " & Padr(invrs("slname"), 40, " "); Space(7)
    Print #a, Space(5); Padr(invrs("add1"), 40, " "); Space(4)
    Print #a, Space(5); Padr(invrs("add2"), 40, " ")
    Print #a, Space(5); Padr(invrs("add3"), 40, " ")
    Print #a, Space(5); Padr(invrs("CITY") & " - " & invrs("PIN"), 40, " ")
    Print #a, Space(5); "TINNO:"; Padr(invrs("TNGST") & " " & invrs("TNGSTDT"), 40, " ")
    Print #a, Space(5); "CST  :"; Padr(invrs("CGST") & " " & invrs("CGSTDT"), 40, " ")
    Print #a, Space(5); "Lorry No  :"; Padr(invrs("vehicle_no"), 20, " ")
    Print #a, Space(5); Space(2)
    LINECOUNT = LINECOUNT + 12
    Set Rs = New Recordset
    Rs.Open "SELECT SCRDESC,QTY,RATE,AMOUNT,uom FROM IG_WINVDT A,IG_SCRAPTYPE B where a.divcode='" & divcode & "' and a.prod_Code=b.SCRTYP and a.invono='" & DataCombo1.Text & "' and a.inv_type='" & DataCombo2.Text & "' ORDER BY INVSNO ", DB, adOpenStatic
    Sno = 1
    Print #a, Space(5); String(84, "-")
    Print #a, Space(5); "ITEM  SCRAP NAME                           QUANTITY    U O M       RATE/       AMOUNT "
    Print #a, Space(5); "  NO.                                                              UNIT              "
    Print #a, Space(5); String(84, "-")
    LINECOUNT = LINECOUNT + 4
    TOTBAG = 0
    TOTKG = 0
    TotValue = 0
    VFREIGHT = 0
   ' Print #a, Space(5); '"Being the value of the following used"
   ' Print #a, Space(5); '"and condemnsed items sold to you"
   'LINECOUNT = LINECOUNT + 2
    Do While Not Rs.EOF
        Print #a, Space(5); Padl(Sno, 5, " "); Space(1); Padr(Rs("SCRDESC"), 34, " "); Space(2); Padl(INF(Rs("QTY"), 3), 9, " "); Space(5); Padr(Rs("uom"), 5, " "); Padl(INF(Rs("RATE"), 2), 10, " "); Padl(INF(Rs("AMOUNT"), 2), 13, " ")
        LINECOUNT = LINECOUNT + 1
        If LINECOUNT >= 60 Then
            Print #a, Space(5); String(84, "-")
            Print #a, Space(5); Chr(12); Chr(18)
            Print #a,
            Print #a, Space(1) + Chr(14) & CENTRE(divname, 42, " ") & Chr(18)
            Print #a, Space(5); String(84, "-")
            Print #a, Space(5); "ITEM  SCRAP NAME                           QUANTITY    U O M       RATE/       AMOUNT "
            Print #a, Space(5); "  NO.                                                              UNIT              "
            Print #a, Space(5); String(84, "-")
            LINECOUNT = 6
        End If
        TotValue = TotValue + Rs("amount")
        Sno = Sno + 1
        Rs.MoveNext
    Loop
    Print #a, Space(5); String(84, "-")
    PAGECALC
    Print #a, Space(5); Space(34); Space(28); "Value :"; Padl(INF(TotValue, 2), 15, " ")
    PAGECALC
    Print #a, Space(5); String(84, "-")
    PAGECALC
    str1 = ""
    Set Rs = New Recordset
    Rs.Open "SELECT DISTINCT BED_PER,SUM(isnull(BED_AMT,0)) AS BED_AMT  FROM IG_WINVDT WHERE  divcode='" & divcode & "' and INVoNO='" & DataCombo1.Text & "' AND BED_PER <>0 GROUP BY BED_PER", DB, adOpenStatic
    BedAmt = 0
    totamount = 0
    Do While Not Rs.EOF
    Set rs1 = New Recordset
    rs1.Open "SELECT DISTINCT INVSNO,BED_PER,SUM(isnull(BED_AMT,0)) AS BED_AMT,sum(isnull(amount,0)) amount FROM IG_WINVDT WHERE divcode='" & divcode & "' and INVoNO='" & DataCombo1.Text & "' AND BED_PER='" & Rs(0) & "' and inv_type='" & DataCombo2.Text & "'GROUP BY BED_PER,INVSNO,TOTALAMT ", DB, adOpenStatic, adLockReadOnly
        Do While Not rs1.EOF
            If str1 = "" Then
                str1 = "BED " & Padr(INF(Rs(0), 2), 4, " ") & " FOR ITEM NO " & rs1("INVSNO")
            Else
                str2 = str2 & "/" & rs1("INVSNO")
            End If
            BedAmt = BedAmt + rs1("BED_AMT")
            totamount = totamount + rs1("amount")
        rs1.MoveNext
        Loop
            Print #a, Space(5); Padr(str1 & str2, 70, " "); Padl(Format(BedAmt, "#0.00"), 14, " ")
            PAGECALC
            totamount = 0
            str1 = ""
            str2 = ""
        Rs.MoveNext
    Loop
    'EDUCATION CESS
    str1 = ""
    Set Rs = New Recordset
    Rs.Open "SELECT DISTINCT EDU_CESSPER,SUM(isnull(EDU_CESSAMT,0)) AS EDU_CESSAMT  FROM IG_WINVDT WHERE  divcode='" & divcode & "' and INVONO='" & DataCombo1.Text & "' AND EDU_CESSPER <>0  and inv_type='" & DataCombo2.Text & "' GROUP BY EDU_CESSPER", DB, adOpenStatic
    EduAmt = 0
    totamount = 0
    Do While Not Rs.EOF
    Set rs1 = New Recordset
    rs1.Open "SELECT DISTINCT INVSNO,EDU_CESSPER,SUM(ISNULL(EDU_CESSAMT,0)) AS EDU_CESSAMT FROM IG_WINVDT WHERE divcode='" & divcode & "' and INVONO='" & DataCombo1.Text & "' AND EDU_CESSPER=" & Rs(0) & " and inv_type='" & DataCombo2.Text & "'GROUP BY INVSNO,EDU_CESSPER", DB, adOpenStatic, adLockReadOnly
        Do While Not rs1.EOF
            If str1 = "" Then
                str1 = "EDU CESS " & Padr(INF(Rs(0), 2), 4, " ") & " FOR ITEM NO " & rs1("INVSNO")
            Else
                str2 = str2 & "/" & rs1("INVSNO")
            End If
            EduAmt = EduAmt + rs1("EDU_CESSAMT")
        rs1.MoveNext
        Loop
            Print #a, Space(5); Padr(str1 & str2, 70, " "); Padl(Format(EduAmt, "#0.00"), 14, " ")
            PAGECALC
            str1 = ""
            str2 = ""
        Rs.MoveNext
    Loop
    'TAX AMOUNT
    str1 = ""
    Set Rs = New Recordset
    Rs.Open "SELECT DISTINCT ST_PER,SUM(ISNULL(ST_AMT,0)) AS ST_AMT  FROM IG_WINVDT WHERE  divcode='" & divcode & "' and INVONO='" & DataCombo1.Text & "' AND ST_PER <>0 and inv_type='" & DataCombo2.Text & "' group BY ST_PER", DB, adOpenStatic
    TaxAmt = 0
    totamount = 0
    Do While Not Rs.EOF
    Set rs1 = New Recordset
    rs1.Open "SELECT DISTINCT INVSNO,ST_PER,SUM(ISNULL(ST_AMT,0)) AS ST_AMT,sum(isnull(amount,0)) amount FROM IG_WINVDT WHERE  divcode='" & divcode & "' and INVONO='" & DataCombo1.Text & "' and inv_type='" & DataCombo2.Text & "'AND ST_PER='" & Rs(0) & "' GROUP BY ST_PER,INVSNO,TOTALAMT ", DB, adOpenStatic
        Do While Not rs1.EOF
            If str1 = "" Then
                str1 = "TAX " & Padr(INF(Rs(0), 2), 4, " ") & " FOR ITEM NO " & rs1("INVSNO")
            Else
                str2 = str2 & "/" & rs1("INVSNO")
            End If
            TaxAmt = TaxAmt + rs1("ST_AMT")
            totamount = totamount + rs1("amount")
        rs1.MoveNext
        Loop
            Print #a, Space(5); Padr(str1 & str2, 70, " ") & Padl(INF(TaxAmt, 2), 14, " ")
            PAGECALC
            totamount = 0
            TaxAmt = 0
            str1 = ""
            str2 = ""
        Rs.MoveNext
    Loop
    
    'SC AMT
    
    str1 = ""
    Set Rs = New Recordset
    Rs.Open "SELECT DISTINCT SC_PER,SUM(ISNULL(SC_AMT,0)) AS SC_AMT  FROM IG_WINVDT WHERE  divcode='" & divcode & "' and INVONO='" & DataCombo1.Text & "' and inv_type='" & DataCombo2.Text & "' AND SC_PER <>0 GROUP BY SC_PER", DB, adOpenStatic
    TaxAmt = 0
    totamount = 0
    Do While Not Rs.EOF
    Set rs1 = New Recordset
    rs1.Open "SELECT DISTINCT INVSNO,SC_PER,SUM(ISNULL(SC_AMT,0)) AS SC_AMT,sum(ISNULL(amount,0)) amount FROM IG_WINVDT WHERE  divcode='" & divcode & "' and INVONO='" & DataCombo1.Text & "' and inv_type='" & DataCombo2.Text & "' AND SC_PER='" & Rs(0) & "' GROUP BY SC_PER,INVSNO,TOTALAMT ", DB, adOpenStatic, adLockReadOnly
        Do While Not rs1.EOF
            If str1 = "" Then
                str1 = "SC  " & Padr(INF(Rs(0), 2), 4, " ") & " FOR ITEM NO " & rs1("INVSNO")
            Else
                str2 = str2 & "/" & rs1("INVSNO")
            End If
            TaxAmt = TaxAmt + rs1("SC_AMT")
            totamount = totamount + rs1("amount")
        rs1.MoveNext
        Loop
            Print #a, Space(5); Padr(str1 & str2, 70, " "); "Value" & Padl(INF(TaxAmt, 2), 14, " ")
            PAGECALC
            str1 = ""
            str2 = ""
        Rs.MoveNext
    Loop
    'IT AMT
    str1 = ""
    Set Rs = New Recordset
    Rs.Open "SELECT DISTINCT IT_PER,SUM(ISNULL(IT_AMT,0)) AS IT_AMT  FROM IG_WINVDT WHERE divcode='" & divcode & "' and INVONO='" & DataCombo1.Text & "' and inv_type='" & DataCombo2.Text & "' AND IT_PER <>0 GROUP BY IT_PER", DB, adOpenStatic
    TaxAmt = 0
    totamount = 0
    Do While Not Rs.EOF
    Set rs1 = New Recordset
    rs1.Open "SELECT DISTINCT INVSNO,IT_PER,SUM(ISNULL(IT_AMT,0)) AS IT_AMT,sum(ISNULL(amount,0)) amount FROM IG_WINVDT WHERE divcode='" & divcode & "' and INVONO='" & DataCombo1.Text & "' and inv_type='" & DataCombo2.Text & "'AND IT_PER='" & Rs(0) & "' GROUP BY IT_PER,INVSNO,TOTALAMT ", DB, adOpenStatic, adLockReadOnly
        Do While Not rs1.EOF
            If str1 = "" Then
                str1 = "IT  " & Padr(INF(Rs(0), 2), 4, " ") & " FOR ITEM NO " & rs1("INVSNO")
            Else
                str2 = str2 & "/" & rs1("INVSNO")
            End If
            TaxAmt = TaxAmt + rs1("IT_AMT")
            totamount = totamount + rs1("amount")
        rs1.MoveNext
        Loop
            Print #a, Space(5); Padr(str1 & str2, 70, " "); Padl(INF(TaxAmt, 2), 14, " ")
            PAGECALC
            str1 = ""
            str2 = ""
        Rs.MoveNext
    Loop
    'ITSC AMT
    str1 = ""
    Set Rs = New Recordset
    Rs.Open "SELECT DISTINCT ITSC_PER,SUM(ISNULL(IT_AMT,0)) AS IT_AMT  FROM IG_WINVDT WHERE divcode='" & divcode & "' and INVONO='" & DataCombo1.Text & "' and inv_type='" & DataCombo2.Text & "' AND ITSC_PER <>0 GROUP BY ITSC_PER", DB, adOpenStatic
    TaxAmt = 0
    totamount = 0
    Do While Not Rs.EOF
    Set rs1 = New Recordset
    rs1.Open "SELECT DISTINCT INVSNO,ITSC_PER,SUM(ISNULL(ITSC_AMT,0)) AS ITSC_AMT,sum(ISNULL(amount,0)) amount FROM IG_WINVDT WHERE   divcode='" & divcode & "' and INVONO='" & DataCombo1.Text & "' and inv_type='" & DataCombo2.Text & "'AND ITSC_PER='" & Rs(0) & "' GROUP BY ITSC_PER,INVSNO,TOTALAMT ", DB, adOpenStatic
        Do While Not rs1.EOF
            If str1 = "" Then
                str1 = "ITSC " & Padr(INF(Rs(0), 2), 4, " ") & " FOR ITEM NO " & rs1("INVSNO")
            Else
                str2 = str2 & "/" & rs1("INVSNO")
            End If
            TaxAmt = TaxAmt + rs1("ITSC_AMT")
            totamount = totamount + rs1("amount")
        rs1.MoveNext
        Loop
            Print #a, Space(5); Padr(str1 & str2, 70, " "); Padl(INF(TaxAmt, 2), 14, " ")
            PAGECALC
            str1 = ""
            str2 = ""
        Rs.MoveNext
    Loop
    
    Set Rs = New Recordset
    Rs.Open "SELECT ISNULL(TOTALAMT,0) MATL_VALUE FROM IG_WINVHD WHERE   divcode='" & divcode & "' and INVONO='" & DataCombo1.Text & "' and inv_type='" & DataCombo2.Text & "'", DB, adOpenStatic
    Print #a, Space(5); String(84, "-")
    PAGECALC
    Print #a, Space(61); "Grand Total : "; Padl(INF(Rs("MATL_VALUE"), 2), 14, " ")
    PAGECALC
    Print #a, Space(5); String(84, "-")
    PAGECALC
    Print #a, Space(20); Chr(27); "E"; "ROUNDED OFF -RS "; Space(10); Padr(INF(Round(Rs("MATL_VALUE"), 0), 2), 19, " "); Chr(27); "F"
    PAGECALC
    Print #a, Space(5); Padr(Num_To_Word(CDbl(Round(Rs("MATL_VALUE"), 0))), 80, " ")
    PAGECALC
    Print #a, Space(5); String(84, "-")
    PAGECALC
    Print #a, Space(5); "E. O.E"
    PAGECALC
    Print #a, Space(5); Space(42); Chr(27); "E"; divname; Chr(27); "F"
    PAGECALC
    Print #a, Space(5)
    PAGECALC
    Print #a, Space(5)
    Print #a, Space(5); Space(63); "Authorised Signatory"
    Print #a, Space(5)
    Print #a, Space(5); 'CENTRE("  Regd.Office :  'Vijayshree'  36, Archbishop Mathias Avenue, Madras - 600 028", 80, " ")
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
ElseIf Repindex = 50 Or Repindex = 0 Then
    Dim InNo1 As String
    Dim intyp1 As String
    InNo1 = DataCombo1.Text
    intyp1 = DataCombo2.Text
    Set Rs = New Recordset
    Rs.Open "Select cust_id from pp_divmas where divcode='" & divcode & "'", DB
    If Not Rs.EOF Then
        CustId = Rs(0)
    End If
    If CustId = "S.T.COTTEX" Then
        Call SCRAPInv_PrePrintSTCotex(intyp1, InNo1)
    ElseIf CustId = "JTCL" Then
        Call InvoicePrePrint1(InNo1)
    ElseIf DivAbbr = "SVTM" Then
        Call SCRAPInv_PrePrintSona(intyp1, InNo1)
    ElseIf CustId = "BANNARI" Then
        Call Inv_PrePrintFormNEW(InNo1, intyp1)
    ElseIf CustId = "SRTL" Then
        Call Inv_PrePrintSRTL(InNo1, intyp1)
    ElseIf CustId = "SEL" Then
         Call Inv_PrePrintSEL(intyp1, InNo1)
    ElseIf UCase(CustId) = "LMW" Then
        Call Inv_PrePrintLMW(InNo1, intyp1)
    ElseIf CustId = "COTTON" Then
         'Call Inv_PrePrint_scm(intyp1, InNo1)
        '  Call Inv_PrePrint_scm(CStr(U), CStr(V), CStr(W), rh1, ln)
        
        Call Inv_PrePrint_scm(CStr(intyp1), CStr(InNo1), CStr(InNo1), CStr(rh1), CStr(ln), (c))
        
    Else
        Call Inv_PrePrintFormShivatext(InNo1, intyp1)
        
    
    End If

    'Call Inv_PrePrintFormNEW(CStr(txtFields(0).Text), CStr(txtFields(1).Text), CStr(txtFields(1).Text), CStr(r1), CStr(l), CInt(io))
    'Call InvoicePrePrint1(InNo)
ElseIf Repindex = 182 Then
    List1.clear
        Screen.MousePointer = 11
        rfooter = ""
 
        Set repfrs = New Recordset
        repfrs.Open "SELECT DISTINCT  DESCRIPTION FROM WVG_PRINTTYPE  WHERE DIVCODE='" & divcode & "' ORDER BY DESCRIPTION", DB, adOpenStatic
        If repfrs.RecordCount > 0 Then
            Do While Not repfrs.EOF
            List1.AddItem repfrs(0)
            repfrs.MoveNext
            Loop
        Else
            MsgBox "No Print Type!!"
        End If
        Screen.MousePointer = 0
        SSTab4.Visible = True
        
End If


Exit Sub
Cmd_Ok_Click_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Cmd_Ok_Click of Form INVOICEPRN", vbInformation, head
End Sub

Private Sub Command1_Click()

List1.clear
        Screen.MousePointer = 11
        rfooter = ""
'        SSTab.Visible = True
        Set repfrs = New Recordset
        repfrs.Open "SELECT DISTINCT  DESCRIPTION FROM WVG_PRINTTYPE  WHERE DIVCODE='" & divcode & "' ORDER BY DESCRIPTION", DB, adOpenStatic
        If repfrs.RecordCount > 0 Then
            Do While Not repfrs.EOF
            List1.AddItem repfrs(0)
            repfrs.MoveNext
            Loop
        Else
            MsgBox "No Print Type!!"
        End If
        Screen.MousePointer = 0
        SSTab4.Visible = True
        
  
End Sub

Private Sub Command3_Click()
      
On Error Resume Next

Dim wdismeter As Double
Dim tbale As Double, grosswt As Double
If Repindex = 182 Then
    Call DeliveryChallan
    Exit Sub
End If
  
wdismeter = 0
    rfooter = ""
    a = 0
    B = List1.ListCount
    List1.ListIndex = 0
    
    Dim bol1 As Boolean
    bol1 = False

    I = 0
    
     'Code added on  24.12.2020
    Set rsinnew = New Recordset
'    rsinnew.Open "select isnull(Qrcode,'') Qrcode ,isnull(sno,0) sno from ig_Weinvoice where  divcode='" & divcode & "' and  isnull(irn_no,'')<>''  AND INV_NO='" & DataCombo1.Text & "' AND INV_TYPE='" & DataCombo2.Text & "' AND convert(date,date)='" & Format(MaskEdBox1(0), "yyyy-mm-dd") & "'", db, adOpenStatic
    rsinnew.Open "select isnull(Qrcode,'') Qrcode ,isnull(sno,0) sno from ig_Weinvoice where  divcode='" & divcode & "' and  isnull(irn_no,'')<>''  AND INV_NO='" & DataCombo1.Text & "' AND INV_TYPE='" & DataCombo2.Text & "'  ", DB, adOpenStatic
    If rsinnew.RecordCount > 0 Then
      strfile = rsinnew(0)
      Sno = rsinnew(1)
    Else
        strfile = ""
        Sno = 0
    End If
    
    ' GenerateBMP StrPtr("c:\SignQR.bmp"), StrPtr(strfile), 1.2, 1.2, QualityLow

'        Set rsIn = New Recordset
'        'rsIn.Open "select Qrcode from ig_Weinvoice where  divcode='" & divcode & "' and sno='" & Sno & "' AND INV_NO='" & Trim(DataCombo1.Text) & "' and  isnull(irn_no,'')<>'' AND  INV_TYPE='" & Trim(DataCombo2.Text) & "' AND convert(date,date)='" & Format(MaskEdBox1(0), "yyyy-mm-dd") & "' ", db, adOpenStatic
'        rsIn.Open "select Qrcode from ig_Weinvoice where  divcode='" & divcode & "' and sno='" & Sno & "' AND INV_NO='" & Trim(DataCombo1.Text) & "' and  isnull(irn_no,'')<>'' AND  INV_TYPE='" & Trim(DataCombo2.Text) & "'   ", db, adOpenStatic
'        If rsIn.EOF = True Then
'        End If
'
'            Dim binObj As ADODB.Stream
'                ''Sql = "SELECT  * FROM ig_Weinvoice WHERE divcode='" & divcode & "' and sno='" & Sno & "' and INV_NO='" & Val(DataCombo1.Text) & "' and  isnull(irn_no,'')<>'' AND INV_TYPE='" & Trim(DataCombo2.Text) & "' AND convert(date,date)='" & Format(MaskEdBox1(0), "yyyy-mm-dd") & "' "
'                Sql = "SELECT  * FROM ig_Weinvoice WHERE divcode='" & divcode & "' and sno='" & Sno & "' and INV_NO='" & Val(DataCombo1.Text) & "' and  isnull(irn_no,'')<>'' AND INV_TYPE='" & Trim(DataCombo2.Text) & "' "
'                Set RSnew = New Recordset
'                RSnew.Open Sql, db, adOpenKeyset, adLockOptimistic
'                If Not (RSnew.BOF And RSnew.EOF) Then
'                         Set binObj = New ADODB.Stream
'                         binObj.Type = adTypeBinary
'                         binObj.Open
'                         binObj.LoadFromFile "c:\SignQR.bmp"
'                         RSnew!QrcodeImg = binObj.Read
'                         RSnew.Update
'                         binObj.Close
'                         Set binObj = Nothing
'                 End If
 'Code added on  24.12.2020
    
    
    ' 23-03-2018 Print Type 'Annamalai.S
    DB.CommandTimeout = 1000
    DB.Execute " set arithabort on "
    DB.Execute "ksp_TableExists TEMP_SSALESPRINTTYPE"
    DB.Execute "CREATE TABLE TEMP_SSALESPRINTTYPE (INV_NO [varchar](12) NULL,INV_TYPE [varchar](4) NULL, ipad [varchar](6),Divcode varchar(3),invsno numeric(4),PRINTHEAD VARCHAR(30))"
    
    
    Do While Not a = B
        If List1.Selected(List1.ListIndex) = True Then
'            If bol1 Then
'                MsgBox "Select any one type", vbInformation, head
'                Exit Sub
'            End If
        bol1 = True
'            If rfooter = "" Then
                rfooter = "'" & List1.List(List1.ListIndex) & "'"
          DB.Execute "INSERT INTO TEMP_SSALESPRINTTYPE  (INV_NO ,INV_TYPE , ipad ,Divcode,invsno,PRINTHEAD ) VALUES('" & DataCombo1.Text & "','" & DataCombo2.Text & "','" & Right(LocalIPAdd, 3) & "','" & divcode & "','" & (a + 1) & "'," & rfooter & ")"
    
        If UCase(CustId) <> "ASM" Then
            Dim clsCryRpt As New clsCrystal
            
            If UCase(CustId) = "SARANYA" Then
                Set clsCryRpt.cryRept = Cry_SSalesInvoice '''14.12.21 changed Cry_saranya_scrap_invoice_gst_new 'Cry_saranya_scrap_invoice_gst
            ElseIf UCase(CustId = "ASM") Then
                Set clsCryRpt.cryRept = Cry_scrapinvoice_GST
            ElseIf UCase(CustId) = "KALSOFTE" Then
                Set clsCryRpt.cryRept = Cry_kalpatharu_invoice ' kalpatharu software Ltd
            ElseIf UCase(CustId = "COTTON") Then
                Set clsCryRpt.cryRept = Cry_SRG_SInv_print
            ElseIf UCase(CustId = "SJS") Then
                Set clsCryRpt.cryRept = Cry_Scrap_Inv
            ElseIf UCase(CustId = "JTCL") Or UCase(CustId = "SKY") Then
                Set clsCryRpt.cryRept = Cry_scrapinvoice_JTCLSKY
            ElseIf UCase(CustId) = "KUMARAGIRI" Then
                If Trim(DataCombo2.Text) = "SC" Then
                    Set clsCryRpt.cryRept = Cry_ScrapSalesInvoicePrint_Kum_SC
                Else
                    Set clsCryRpt.cryRept = Cry_Kum_SSales_Invoice
                End If
            Else
                Set clsCryRpt.cryRept = Cry_scrapinvoice_GST_old
            End If
                           
          clsCryRpt.CrystalPrint
          CrystalReport1.Reset
          CrystalReport1.Connect = connectstring
          CrystalReport1.ReportFileName = KALFOLDERDATA & "ScrapSales.rpt"
    
          CrystalReport1.ParameterFields(0) = "@DIVCODE;" & divcode & ""
          CrystalReport1.ParameterFields(1) = "@INV_NO;" & Trim(DataCombo1.Text) & ""
          CrystalReport1.ParameterFields(2) = "@INV_TYPE;" & Trim(DataCombo2.Text) & ""
          
          CrystalReport1.Formulas(0) = "invHead=" & Trim(rfooter) & ""
          CrystalReport1.WindowShowPrintSetupBtn = True
          CrystalReport1.WindowShowSearchBtn = True
          CrystalReport1.WindowState = crptMaximized
          SendKeys "{ENTER}"
          SendKeys "{ENTER}"
          CrystalReport1.Action = 1
          CrystalReport1.PrinterCopies = 1
          Screen.MousePointer = 0
  End If
 
        End If
        If Not B - 1 = List1.ListIndex Then List1.ListIndex = List1.ListIndex + 1
        a = a + 1
        I = I + 1
    Loop
 If UCase(CustId) = "ASM" Then
                Dim Crycls_Invoice_GST1 As New clsCrystal
  
                Set Crycls_Invoice_GST1.cryRept = Cry_Gst_Invoice_OverAll_Print
                
                Crycls_Invoice_GST1.CrystalPrint
                
                CrystalReport1.Reset
                CrystalReport1.Connect = connectstring
                CrystalReport1.ReportFileName = KALFOLDERDATA & "ScrapSales.rpt"
'                DOCDT = Format(MaskEdBox1(0).Text, "yyyy-MM-dd")
                CrystalReport1.ParameterFields(0) = "@DIVCODE ;" & divcode
                CrystalReport1.ParameterFields(1) = "@INV_NO ;" & DataCombo1.Text
                CrystalReport1.ParameterFields(2) = "@INV_TYPE  ;" & DataCombo2.Text
                CrystalReport1.ParameterFields(3) = "@TempTable  ;" & Right(LocalIPAdd, 3)
 
                CrystalReport1.WindowShowPrintSetupBtn = True
                CrystalReport1.WindowShowSearchBtn = True
                CrystalReport1.WindowState = crptMaximized
                
                SendKeys "{ENTER}"
                CrystalReport1.Action = 1
                CrystalReport1.PrinterCopies = 1
                Screen.MousePointer = 0
    End If
    SSTab4.Visible = False
    Exit Sub



    
End Sub

Private Sub DataCombo2_Change()
On Error GoTo DataCombo2_Change_Error

Set Rs = New Recordset
If Repindex = 182 Then
    Rs.Open "select distinct A.invono from ig_winvhd A where A.invdt between '" & Format(yfdate, "DD-MMM-YY") & "' and '" & Format(yldate, "DD-MMM-YY") & "'  and A.divcode='" & divcode & "' and inv_type='" & DataCombo2.Text & "'", DB, adOpenStatic
Else
    Rs.Open "select distinct A.invono from ig_winvhd A where A.invdt between '" & Format(yfdate, "DD-MMM-YY") & "' and '" & Format(yldate, "DD-MMM-YY") & "'  and A.divcode='" & divcode & "' and inv_type='" & DataCombo2.Text & "'", DB, adOpenStatic
End If

If Not Rs.EOF Then
    Set DataCombo1.RowSource = Rs
    DataCombo1.ListField = "invono"
    Set DataCombo1.RowSource = Rs
    DataCombo3.ListField = "invono"
    Set DataCombo3.RowSource = Rs
    
    Rs.MoveFirst
    DataCombo1.Text = Rs(0)
    
    
    Rs.MoveLast
    DataCombo3.Text = Rs(0)
End If


Exit Sub
DataCombo2_Change_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure DataCombo2_Change of Form INVOICEPRN", vbInformation, head

End Sub
 

Private Sub DTPicker1_Change()
If Repindex = 182 Then

        Set rs1 = New Recordset
        rs1.Open "Select distinct inv_type from ig_winvhd where divcode='" & divcode & "' and invdt ='" & Format(DTPicker1.value, "yyyy-MM-dd") & "'   and divcode='" & divcode & "' AND NOT INV_TYPE=' '", DB, adOpenStatic
 

        If Not rs1.EOF Then
          Set DataCombo2.RowSource = rs1
            DataCombo2.ListField = "Inv_type"
            rs1.MoveFirst
            DataCombo2.Text = rs1(0)
        Else
            DataCombo2.Text = ""
        End If
        
        Set Rs = New Recordset

        Rs.Open "select distinct A.invono from ig_winvhd A where A.invdt = '" & Format(DTPicker1.value, "yyyy-MM-dd") & "'  and A.divcode='" & divcode & "' and inv_type='" & DataCombo2.Text & "'", DB, adOpenStatic

        If Not Rs.EOF Then
           
            Set DataCombo1.RowSource = Rs
            Set DataCombo3.RowSource = Rs
            DataCombo1.ListField = "invono"
            DataCombo3.ListField = "invono"
            
            Rs.MoveFirst
            DataCombo1.Text = Rs(0)
            Rs.MoveLast
            DataCombo3.Text = Rs(0)
        Else
            DataCombo1.Text = ""
            DataCombo3.Text = ""
        End If

End If
End Sub


Private Sub Form_Load()
On Error GoTo Form_Load_Error

Set DB = New Connection
DB.Open connectstring

If Repindex = "182" Then
    Label1.Caption = "From Invoice"
    Label5.Visible = True
    DTPicker1.Visible = True
    
    Label4.Visible = True
    DataCombo3.Visible = True
    
    Cmd_Ok.Caption = "Customized"
    Label3.Caption = "Delivery Challan"
End If


Set rs1 = New Recordset
If Repindex = 182 Then
    rs1.Open "Select distinct inv_type from ig_winvhd where invdt between '" & Format(fnmfdate(pdate), "yyyy-MM-dd") & "' and '" & Format(fnmldate(pdate), "yyyy-MM-dd") & "'  and divcode='" & divcode & "' AND NOT INV_TYPE=' '", DB, adOpenStatic
Else
    rs1.Open "Select distinct inv_type from ig_winvhd where invdt between '" & Format(yfdate, "DD-MMM-YY") & "' and '" & Format(yldate, "DD-MMM-YY") & "'  and divcode='" & divcode & "' AND NOT INV_TYPE=' '", DB, adOpenStatic
End If

If Not rs1.EOF Then
  Set DataCombo2.RowSource = rs1
    DataCombo2.ListField = "Inv_type"
    rs1.MoveFirst
    DataCombo2.Text = rs1(0)
End If

Set Rs = New Recordset

If Repindex = 182 Then
    Rs.Open "select distinct A.invono from ig_winvhd A where A.invdt between '" & Format(fnmfdate(pdate), "yyyy-MM-dd") & "' and '" & Format(fnmldate(pdate), "yyyy-MM-dd") & "'  and A.divcode='" & divcode & "' and inv_type='" & DataCombo2.Text & "'", DB, adOpenStatic
Else
    Rs.Open "select distinct A.invono from ig_winvhd A where A.invdt between '" & Format(yfdate, "DD-MMM-YY") & "' and '" & Format(yldate, "DD-MMM-YY") & "'  and A.divcode='" & divcode & "' and inv_type='" & DataCombo2.Text & "'", DB, adOpenStatic
End If

If Not Rs.EOF Then
   
    Set DataCombo1.RowSource = Rs
    Set DataCombo3.RowSource = Rs
    DataCombo1.ListField = "invono"
    DataCombo3.ListField = "invono"
    
    Rs.MoveFirst
    DataCombo1.Text = Rs(0)
    Rs.MoveLast
    DataCombo3.Text = Rs(0)
    
End If


Exit Sub
Form_Load_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure Form_Load of Form INVOICEPRN", vbInformation, head
End Sub

Public Sub PRNHEAD()
On Error GoTo PRNHEAD_Error

Print #a,
Print #a, Space(5); String(82, "-")
Print #a, Space(5); "BAG NO   GROSS WT     TARE    BAG NO   GROSS  WT     TARE   BAG NO  GROSS WT  TARE "
Print #a, Space(5); String(82, "-")


Exit Sub
PRNHEAD_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure PRNHEAD of Form INVOICEPRN", vbInformation, head
End Sub


Public Sub PAGECALC()
On Error GoTo PAGECALC_Error

LINECOUNT = LINECOUNT + 1
If LINECOUNT >= 61 Then
    Print #a, Space(5); String(84, "-")
    Print #a, Space(5); Chr(12); Chr(18)
    Print #a,
    Print #a, Space(1) + Chr(14) & CENTRE(divname, 42, " ") & Chr(18)
    LINECOUNT = 1
End If


Exit Sub
PAGECALC_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure PAGECALC of Form INVOICEPRN", vbInformation, head
End Sub


Private Sub DeliveryChallan()
On Error GoTo DeliveryChallan_Error

Dim wdismeter As Double
Dim tbale As Double, grosswt As Double

  
wdismeter = 0
    rfooter = ""
    a = 0
    B = List1.ListCount
    List1.ListIndex = 0
    
    Dim bol1 As Boolean
    bol1 = False

    I = 0
 
    DB.CommandTimeout = 1000
    DB.Execute " set arithabort on "
    DB.Execute "ksp_TableExists TEMP_SSALESPRINTTYPE"
    DB.Execute "CREATE TABLE TEMP_SSALESPRINTTYPE (INV_NO [varchar](12) NULL,INV_TYPE [varchar](4) NULL, ipad [varchar](20),Divcode varchar(3),invsno numeric(4),PRINTHEAD VARCHAR(50))"
    
    
    Do While Not a = B
        If List1.Selected(List1.ListIndex) = True Then

        bol1 = True
                rfooter = "'" & List1.List(List1.ListIndex) & "'"
          DB.Execute "INSERT INTO TEMP_SSALESPRINTTYPE  (INV_NO ,INV_TYPE , ipad ,Divcode,invsno,PRINTHEAD ) VALUES('" & DataCombo1.Text & "','" & DataCombo2.Text & "','" & LocalIPAdd & "','" & divcode & "','" & (a + 1) & "'," & rfooter & ")"

        End If
        
        If Not B - 1 = List1.ListIndex Then List1.ListIndex = List1.ListIndex + 1
        a = a + 1
        I = I + 1
    Loop
 
 
        Dim clsCryRpt As New clsCrystal
 
        Set clsCryRpt.cryRept = Cry_DeliveryChallan_SS
                             
          clsCryRpt.CrystalPrint
          CrystalReport1.Reset
          CrystalReport1.Connect = connectstring
          CrystalReport1.ReportFileName = KALFOLDERDATA & "ScrapSales.rpt"
    
          CrystalReport1.ParameterFields(0) = "@DIVCODE;" & divcode & ""
          CrystalReport1.ParameterFields(1) = "@FINV_NO;" & Trim(DataCombo1.Text) & ""
          CrystalReport1.ParameterFields(2) = "@TINV_NO;" & Trim(DataCombo3.Text) & ""
          CrystalReport1.ParameterFields(3) = "@INV_TYPE;" & Trim(DataCombo2.Text) & ""
          CrystalReport1.ParameterFields(4) = "@TempTable;" & Trim(LocalIPAdd) & ""
          
          CrystalReport1.WindowShowPrintSetupBtn = True
          CrystalReport1.WindowShowSearchBtn = True
          CrystalReport1.WindowState = crptMaximized
          
          SendKeys "{ENTER}"
          SendKeys "{ENTER}"
          CrystalReport1.Action = 1
          CrystalReport1.PrinterCopies = 1
          Screen.MousePointer = 0
 
Exit Sub
DeliveryChallan_Error:
    MsgBox "Error " & err.Number & " (" & err.Description & ") in procedure DeliveryChallan of Form INVOICEPRN", vbInformation, head
End Sub

 
