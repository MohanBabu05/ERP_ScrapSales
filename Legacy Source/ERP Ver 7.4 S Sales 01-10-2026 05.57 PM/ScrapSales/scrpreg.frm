VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form scrpreg 
   Caption         =   "SCRAP RECEIPT REGISTER"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form4"
   MDIChild        =   -1  'True
   ScaleHeight     =   11055
   ScaleWidth      =   20370
   WindowState     =   2  'Maximized
   Begin MSDataListLib.DataCombo DataCombo1 
      Height          =   315
      Left            =   5250
      TabIndex        =   8
      Top             =   4440
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   556
      _Version        =   393216
      Text            =   ""
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Cancel"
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
      Left            =   6000
      TabIndex        =   1
      Top             =   5670
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Report"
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
      Left            =   4440
      TabIndex        =   0
      Top             =   5670
      Width           =   1095
   End
   Begin Crystal.CrystalReport CR1 
      Left            =   1320
      Top             =   7200
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
      WindowShowRefreshBtn=   -1  'True
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   375
      Left            =   5250
      TabIndex        =   2
      Top             =   3900
      Width           =   1425
      _ExtentX        =   2514
      _ExtentY        =   661
      _Version        =   393216
      Format          =   144244737
      CurrentDate     =   39263
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   375
      Left            =   5250
      TabIndex        =   3
      Top             =   3330
      Width           =   1425
      _ExtentX        =   2514
      _ExtentY        =   661
      _Version        =   393216
      Format          =   144244737
      CurrentDate     =   39263
   End
   Begin MSDataListLib.DataCombo DataCombo2 
      Height          =   315
      Left            =   5250
      TabIndex        =   10
      Top             =   5040
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   556
      _Version        =   393216
      Text            =   ""
   End
   Begin VB.Label Label5 
      Caption         =   "To Department"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   3150
      TabIndex        =   9
      Top             =   5100
      Width           =   1905
   End
   Begin VB.Label Label4 
      Caption         =   "From Department"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   3150
      TabIndex        =   7
      Top             =   4470
      Width           =   2025
   End
   Begin VB.Label Label3 
      Caption         =   "To Date"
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
      Left            =   3150
      TabIndex        =   6
      Top             =   3950
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "From Date"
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
      Left            =   3150
      TabIndex        =   5
      Top             =   3400
      Width           =   1215
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "Scrap Receipt Register"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   375
      Left            =   2160
      TabIndex        =   4
      Top             =   2640
      Width           =   7095
   End
   Begin VB.Shape Shape1 
      Height          =   3855
      Left            =   2160
      Top             =   2640
      Width           =   7095
   End
End
Attribute VB_Name = "scrpreg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
   '  w = ""
   ' z = ""
   ' Y = ""
   ' X = ""
   ' s = ""
   ' u = Format(DTPicker1.Value, "yyyy/mm/dd")
   ' v = Format(DTPicker2.Value, "yyyy/mm/dd")
   ' Call SalesDayBook3scrp(CStr(u), CStr(v), CStr(w), CStr(z), CStr(Y), CStr(X), CStr(s))
Dim DB As Connection
Dim Rs As Recordset, rs1 As Recordset, RS2 As Recordset

Private Sub Command1_Click()
DB.Execute "delete from scrprecpt"
'db.Execute "insert into scrprecpt select distinct a.recptno,a.recptdt,a.depcode,c.depname,b.scrdesc,b.uom,sum(b.qty) from ig_wrechd a,ig_wrecdt b,in_dep c where a.divcode='" & divcode & "' and a.divcode=b.divcode and a.recptno=b.recptno and a.recptdt=b.recptdt  and a.depcode=c.depcode group by a.recptno,a.recptdt,a.depcode,c.depname,b.scrdesc,b.uom"

If Repindex = 2 Then

    If Left(DataCombo1, 3) > Left(DataCombo2, 3) Then
        MsgBox "From Department Not Greater than To Department", vbCritical, head
        Exit Sub
    End If
    
    Set Rs = New Recordset
    Rs.Open "select * from in_dep where divcode ='" & divcode & "' and depcode = '" & Trim(Mid(DataCombo1, 1, InStr(1, DataCombo1, "--") - 1)) & "'", DB, adOpenStatic
    If Rs.EOF Then
        MsgBox "Select From Department Name", vbCritical, head
        Exit Sub
    End If
    Set Rs = New Recordset
    Rs.Open "select * from in_dep where divcode ='" & divcode & "' and depcode = '" & Trim(Mid(DataCombo1, 1, InStr(1, DataCombo1, "--") - 1)) & "'", DB, adOpenStatic
    If Rs.EOF Then
        MsgBox "Select From Department Name", vbCritical, head
        Exit Sub
    End If
    If UCase(CustId) = "CHERAN" Then
        DB.Execute "insert into scrprecpt (recptno,recptdt,depcode,depname,scrtyp,scrdesc,uom,qty,value,rate) select distinct a.recptno,a.recptdt,a.depcode,c.depname,b.scrtyp,b.scrdesc,b.uom,sum(b.qty),sum(Value) value,Rate from ig_wrechd a Inner join ig_wrecdt b on  a.divcode=b.divcode and a.recptno=b.recptno and a.recptdt=b.recptdt   Inner  join in_dep c on a.divcode= c.divcode and a.depcode=c.depcode where a.divcode='" & divcode & "' and a.recptdt>='" & Format(DTPicker1.value, "yyyy-mm-dd") & "' and a.recptdt<='" & Format(DTPicker2.value, "yyyy-mm-dd") & "' and a.depcode between '" & Left(DataCombo1, 3) & "' and '" & Left(DataCombo2, 3) & "'  group by a.recptno,a.recptdt,a.depcode,c.depname,b.scrtyp,b.scrdesc,b.uom,Rate"
    Else
        DB.Execute "insert into scrprecpt (recptno,recptdt,depcode,depname,scrtyp,scrdesc,uom,qty) select distinct a.recptno,a.recptdt,a.depcode,c.depname,b.scrtyp,b.scrdesc,b.uom,sum(b.qty) from ig_wrechd a Inner join ig_wrecdt b on  a.divcode=b.divcode and a.recptno=b.recptno and a.recptdt=b.recptdt   Inner  join in_dep c on a.divcode= c.divcode and a.depcode=c.depcode where a.divcode='" & divcode & "' and a.recptdt>='" & Format(DTPicker1.value, "yyyy-mm-dd") & "' and a.recptdt<='" & Format(DTPicker2.value, "yyyy-mm-dd") & "' and a.depcode between '" & Left(DataCombo1, 3) & "' and '" & Left(DataCombo2, 3) & "'  group by a.recptno,a.recptdt,a.depcode,c.depname,b.scrtyp,b.scrdesc,b.uom"
    End If
    mrpname = " Receipt From " & Format(DTPicker1.value, "dd/mm/yy") & " TO " & Format(DTPicker2.value, "dd/mm/yy") & Space(5) & "From Department " & Mid(DataCombo1.Text, InStr(1, DataCombo1.Text, "--") + 2) & " To " & Mid(DataCombo2.Text, InStr(1, DataCombo2.Text, "--") + 2)
Else
    mrpname = " Receipt From " & Format(DTPicker1.value, "dd/mm/yy") & " TO " & Format(DTPicker2.value, "dd/mm/yy")
    If UCase(CustId) = "CHERAN" Then
        DB.Execute "insert into scrprecpt (recptno,recptdt,depcode,depname,scrtyp,scrdesc,uom,qty,value,Rate) select distinct a.recptno,a.recptdt,a.depcode,c.depname,b.scrtyp,b.scrdesc,b.uom,sum(b.qty) ,sum(Value),Rate Rate from ig_wrechd a Inner join ig_wrecdt b on  a.divcode=b.divcode and a.recptno=b.recptno and a.recptdt=b.recptdt   Inner  join in_dep c on a.divcode= c.divcode and a.depcode=c.depcode where a.divcode='" & divcode & "' and a.recptdt>='" & Format(DTPicker1.value, "yyyy-mm-dd") & "' and a.recptdt<='" & Format(DTPicker2.value, "yyyy-mm-dd") & "' group by a.recptno,a.recptdt,a.depcode,c.depname,b.scrtyp,b.scrdesc,b.uom,Rate"
    Else
        DB.Execute "insert into scrprecpt (recptno,recptdt,depcode,depname,scrtyp,scrdesc,uom,qty) select distinct a.recptno,a.recptdt,a.depcode,c.depname,b.scrtyp,b.scrdesc,b.uom,sum(b.qty) from ig_wrechd a Inner join ig_wrecdt b on  a.divcode=b.divcode and a.recptno=b.recptno and a.recptdt=b.recptdt   Inner  join in_dep c on a.divcode= c.divcode and a.depcode=c.depcode where a.divcode='" & divcode & "' and a.recptdt>='" & Format(DTPicker1.value, "yyyy-mm-dd") & "' and a.recptdt<='" & Format(DTPicker2.value, "yyyy-mm-dd") & "' group by a.recptno,a.recptdt,a.depcode,c.depname,b.scrtyp,b.scrdesc,b.uom"
    End If
    
End If
Set Rs = New Recordset
Rs.Open "select * from scrprecpt", DB, adOpenStatic
If Rs.EOF Then
    MsgBox "No Records Found"
    Exit Sub
Else

    Set rs1 = New Recordset
    rs1.Open "select ISNULL(DIV_PRINTNAME,divname) as divname,isnull(DIV_UNITNAME,'') unit from pp_divmas where divcode='" & divcode & "'", DB, adOpenStatic
'   CR1.Connect = ConnectionString
'   CR1.ReportFileName = App.Path & "\scrprecpt.rpt"
'
'   CrystalReport1.ReportFileName = Mid$(App.Path, 1, InStrRev(App.Path, "\", Len(App.Path))) & "Report\" & "Invy\ISSUE_RETURN.rpt"
'
'   CR1.ReportFileName = Mid$(App.Path, 1, InStrRev(App.Path, "\", Len(App.Path))) & "Report\" & "scrap\scrprecpt.rpt"
    
    Set DB = New Connection
    DB.Open connectstring
       Dim Cry_Scrapsalesreceipt As New clsCrystal
    If Repindex = 2 Then
        If UCase(CustId) = "CHERAN" Then
            Set Cry_Scrapsalesreceipt.cryRept = Cry_ReceiptDepartment
        Else
            Set Cry_Scrapsalesreceipt.cryRept = Cry_Scrapsales_receiptDept
        End If
        Cry_Scrapsalesreceipt.CrystalPrint
    Else
     If UCase(CustId) = "CHERAN" Then
        Set Cry_Scrapsalesreceipt.cryRept = Cry_ReceiptDate
     Else
        Set Cry_Scrapsalesreceipt.cryRept = Cry_Scrapsales_receipt
     End If
        Cry_Scrapsalesreceipt.CrystalPrint
    End If
    CR1.Reset
    CR1.Connect = connectstring
    CR1.ReportFileName = KALFOLDERDATA & "ScrapSales.rpt"
    CR1.Formulas(0) = "sdate= '" & mrpname & "'"
    
    CR1.Formulas(1) = "div='" & rs1(0).value & "'"
    CR1.Formulas(2) = "unit='" & rs1(1).value & "'"
    CR1.WindowShowPrintSetupBtn = True
    CR1.WindowShowSearchBtn = True
    CR1.WindowState = crptMaximized
    
    SendKeys "{ENTER}"
    CR1.Action = 1
    CR1.PrinterCopies = 1
    Screen.MousePointer = 0
End If

End Sub

Private Sub Command2_Click()
Unload Me
End Sub
Private Sub Form_Load()
 Set DB = New Connection
   DB.CursorLocation = adUseClient
   DB.Open "PROVIDER=MSDataShape;" & connectstring
   DTPicker1.value = Date
   DTPicker2.value = Date
   If Repindex = 1 Then
        Label4.Visible = False
        Label5.Visible = False
        DataCombo1.Visible = False
        DataCombo2.Visible = False
   Else
        Set rs1 = New Recordset
        rs1.Open "Select distinct depcode + '--' + depname  as deptname,depcode from in_dep where divcode ='" & divcode & "' order by depcode ", DB, adOpenStatic
        Set DataCombo1.RowSource = rs1
        Set DataCombo2.RowSource = rs1
        DataCombo1.ListField = "deptname"
        DataCombo2.ListField = "deptname"
        If Not rs1.EOF Then
            rs1.MoveFirst
            DataCombo1.Text = rs1(0)
            rs1.MoveLast
            DataCombo2.Text = rs1(0)
        End If
        Label4.Visible = True
        Label5.Visible = True
        DataCombo1.Visible = True
        DataCombo2.Visible = True
   End If
End Sub

