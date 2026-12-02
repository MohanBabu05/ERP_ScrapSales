VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form WasteInvoiceRep1 
   Caption         =   "Waste Invoice Printing"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   12495
   ScaleWidth      =   22920
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   3180
      Left            =   1440
      TabIndex        =   0
      Top             =   1620
      Width           =   7455
      Begin VB.CommandButton Command1 
         Caption         =   "&Ok"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   1890
         TabIndex        =   2
         Top             =   2070
         Width           =   1455
      End
      Begin VB.CommandButton Command2 
         Caption         =   "&Cancel"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   4125
         TabIndex        =   1
         Top             =   2055
         Width           =   1365
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Height          =   315
         Left            =   3600
         TabIndex        =   3
         Top             =   1080
         Width           =   2100
         _ExtentX        =   3704
         _ExtentY        =   556
         _Version        =   393216
         Text            =   "DataCombo1"
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H80000002&
         Caption         =   "Pre Prented Invoice"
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
         Height          =   360
         Index           =   1
         Left            =   -15
         TabIndex        =   5
         Top             =   135
         Width           =   7455
      End
      Begin VB.Label Label1 
         Caption         =   "Select Invoice No."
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
         Index           =   0
         Left            =   1440
         TabIndex        =   4
         Top             =   1125
         Width           =   1920
      End
   End
End
Attribute VB_Name = "WasteInvoiceRep1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Rs As Recordset
Dim DB As Connection
Dim RPTV As Report.ReportView
Dim a As Integer
Dim Wt As Double, TotPacks As Double, TotValue As Double
Dim RSS As New Recordset
Dim rs1 As New Recordset
Dim gpass As New Recordset
Private Sub Command1_Click()
Dim RS2 As Recordset
Set RPTV = New Report.ReportView
a = FreeFile
Wt = 0
TotPacks = 0
TotValue = 0
Close
'Open "C:\WasteInv.TXT" For Output As #a
Open KALFOLDERDATA & "\WasteInv.TXT" For Output As #a
Print #a,
Print #a,
Print #a,
Set Rs = New Recordset
Rs.Open "select divname, add1, add2, add3, city,tngst, cgst, cgstdt from pp_divmas where divcode = '" & divcode & "'", DB, adOpenStatic, adLockReadOnly
Set RSS = New Recordset
RSS.Open "SELECT DATE FROM IG_INVHD WHERE INV_NO='" & DataCombo1.Text & "' AND INV_TYPE LIKE 'W%'", DB, adOpenStatic
Set Rs = New Recordset
Rs.Open "select a.vehicle_no, a.cons_add1, a.cons_add2, a.cons_add3,CESS_PER,CESS_AMT,TAX_AMT,0 AS rcno,0 AS cessno,NULL cessdt,0 AS formxxno,NULL AS formxxdt,cust_code from IG_INVHD a where a.divcode = '" & divcode & "' and inv_no = '" & DataCombo1.Text & "' and inv_type like 'W%'", DB, adOpenStatic, adLockReadOnly
Dim taxpar As New ADODB.Recordset
Set taxpar = New Recordset
taxpar.Open "select description ,SC_PER from ig_tax a,ig_invdt b where a.tax_code=b.tax_code and b.inv_no= '" & DataCombo1.Text & "' ", DB, adOpenStatic, adLockReadOnly
If Rs.EOF = False Then
    Dim MEMCESPER As Variant
    Dim MEMCESAMT As Variant
    Dim MEMTAXAMT As Variant
    MEMCESPER = Rs("CESS_PER")
    MEMCESAMT = Rs("CESS_AMT")
    MEMTAXAMT = Rs("TAX_AMT")
Else
    MEMCESPER = 0
    MEMCESAMT = 0
    MEMTAXAMT = 0
End If
Set RS2 = New ADODB.Recordset
RS2.Open "select a.inv_no,a.cess_amt,a.ins_per as insper ,isnull(a.freight,0) as freight,a.ins_amt,a.cex_inv_no,a.date,a.cust_code,a.matl_value,a.charity,a.bed_amt,a.aed_amt,a.tax_amt,a.lsc_amt,a.total_amt,a.lr_no as lrno,a.lr_date as lrdate,a.cons_add1 as cadd1,a.cons_add2 as cadd2,a.cons_add3 as cadd3,a.cons_add4 as cadd4,isnull(a.cex_inv_no,'   ') as ceino,a.date as cedate,b.slname,isnull(b.tngst,' ') as tngst,isnull(b.tngstdt, ' ') as tngstdt,isnull(b.ecc,0) as ecc,isnull(b.cgst,' ') as cgst,ISNULL(b.cgstdt,' ') AS cgstdt,b.add1,isnull(b.add2,' ') as add2,isnull(b.add3,'') as add3,c.name as city,a.cons_add1,a.cons_add2,a.cons_add3,a.cons_add4,a.lr_no as lr_no,a.lr_date,a.pre_time,a.rem_time,a.vehicle_no,a.pla_no,a.rg23a_no,a.rg23c_no,a.rnd_off,a.cess_per,a.inv_type,e.name as carname " & _
"from IG_INVHD a,fa_slmas b,ig_area c,ig_area d,ig_carrier e where divcode='" & divcode & "' and a.inv_type like 'W%' and inv_no ='" & DataCombo1.Text & "' and a.cust_code=b.slcode and b.areacode *=d.area_code and a.despatch_to *=c.area_code  and e.carrier_code =* a.carrier_code", DB, adOpenStatic
Print #a,
For I = 0 To 10
    Print #a,
Next
If RS2.RecordCount > 0 Then
    Print #a, Space(10) & Chr(15) & Chr(27) & "E" & Padr(CStr(RS2("slname")), 39, " ") & Chr(27) & "F" & Chr(18) & Space(29) & RS2(0)
    Print #a,
    Print #a, Space(10) & Padr(RS2("add1"), 40, " ") & Space(11) & Format(RS2("date"), "dd/mm/yyyy")
    Print #a,
    Print #a, Space(10) & Padr(RS2("add2"), 40, " ")
    Print #a,
    Print #a, Space(10) + Padr(RS2("add3"), 40, " ")
    Print #a, Space(10) + Padr(" ", 40, " ") & Space(15) & Padr(RS2("tngst"), 15, " ")
Else
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
End If
Print #a,
Print #a,
Dim a1 As String
Print #a,
Print #a,
Print #a,
Set rs1 = New Recordset
rs1.Open "SELECT slname,isnull(tngst,' ') as tngst,isnull(tngstdt,' ')as tngstdt,isnull(cgst,' ') as cgst,isnull(cgstdt,' ') as cgstdt from fa_slmas where slcode='" & Rs("cust_code") & "'", DB, adOpenStatic
Set Rs = New Recordset
Rs.Open "select a.description, b.packs, b.nett_kgs, b.RATE_EX as rate_nett, b.value,C.DESCRIPTION AS TYPE from ig_product a, IG_INVDT b,IG_PACKTYPE C where a.divcode = b.divcode and a.product_code = b.product_code AND A.PACK_TYPE=C.PACK_TYPE and b.inv_no = '" & DataCombo1.Text & "' and b.inv_type like 'W%' ", DB, adOpenStatic, adLockReadOnly
Rs.MoveFirst
Wt = 0
TotPacks = 0
TotValue = 0
totqty = 0
serial_no = 1
Do While Not Rs.EOF
   Print #a, Space(5) & Padr(serial_no, 6, " ") & Padr(Rs("description"), 19, " ") & Padl(Rs("packs"), 5, " ") & Space(1) & Padr(Rs("TYPE"), 7, " ") & Padl(INF(Rs("nett_kgs"), 0), 5, " ") & Space(1) & Padl(Right(INF(Rs("nett_kgs"), 3), 3), 6, " ") & Padl(INF(Rs("rate_nett"), 0), 4, " ") & Space(2) & Padl(Right(INF(Rs("rate_nett"), 2), 2), 2, " ") & Space(1) & Padl(INF(Rs("value"), 0), 8, " ") & Space(2) & Padl(Right(INF(Rs("value"), 2), 2), 3, " ")
   Wt = Wt + Rs("nett_kgs")
   TotPacks = TotPacks + Rs("packs")
   totqty = totqty + Rs("nett_kgs")
   TotValue = TotValue + (Rs("value"))
   Rs.MoveNext
   serial_no = serial_no + 1
Loop
Print #a,
Print #a,
Print #a, Space(31) & "----------" & Space(1) & "-------------" & Space(9) & "-------------" '4) &'  Padl(INF(TotValue, 2), 20, " ") & Chr(179)
'Print #a, Space(5) & Padr(serial_no, 4, " ") & Padr(RS("description"), 19, " ") & Space(3) & Padl(RS("packs"), 5, " ") & Space(1) & Padr(RS("TYPE"), 7, " ") & Padl(INF(RS("nett_kgs"), 0), 5, " ") & Space(1) & Padl(Right(INF(RS("nett_kgs"), 3), 3), 6, " ") & Padl(INF(RS("rate_nett"), 0), 4, " ") & Space(2) & Padl(Right(INF(RS("rate_nett"), 2), 2), 2, " ") & Padl(INF(RS("value"), 0), 6, " ") & Space(2) & Padl(Right(INF(RS("value"), 2), 2), 3, " ")
Print #a, Space(30) & Padl(TotPacks, 5, " ") & Space(1) & Padr("BALES", 7, " ") & Padl(INF(totqty, 0), 5, " ") & Padl(Right(INF(totqty, 3), 3), 7, " ") & Space(9) & Padl(INF(TotValue, 0), 8, " ") & Space(2) & Padl(Right(INF(TotValue, 2), 2), 3, " ")
If Not MEMCESAMT = 0 Then
    Print #a,
    Print #a, Space(15) & "Market Committe Cess " & Padl(MEMCESPER, 3, " ") & "%    " & Space(19) & Padl(INF(MEMCESAMT, 0), 9, " ") & Space(2) & Padl(Right(INF(MEMCESAMT, 2), 2), 3, " ")
    Print #a, Space(67) & "----------"
'    Print #a, Space(59) & Padl(INF(Val(MEMCESAMT) + TotValue, 2), 14, " ")
    Print #a, Space(66) & Padl(INF(Val(MEMCESAMT) + TotValue, 0), 6, " ") & Space(2) & Padl(Right(INF(Val(MEMCESAMT) + TotValue, 2), 2), 3, " ")
    Print #a,
End If
If taxpar.RecordCount > 0 Then
    Print #a, Space(15) & Padr(taxpar(0), 28, " ") & Space(23) & Padl(INF(MEMTAXAMT, 0), 6, " ") & Space(2) & Padl(Right(INF(MEMTAXAMT, 2), 2), 3, " ")
Else
    Print #a, Space(15) & Padr(" ", 28, " ") & Space(23) & Padl(INF(MEMTAXAMT, 0), 6, " ") & Space(2) & Padl(Right(INF(MEMTAXAMT, 2), 2), 3, " ")
End If
memsur = ((Val(MEMTAXAMT) * 5) / 100)
Print #a,
Print #a, Space(15) & "Surcharge @ 5%" & Space(37) & Padl(INF(memsur, 0), 6, " ") & Space(2) & Padl(Right(INF(memsur, 2), 2), 3, " ")
Print #a, Space(64) & "-------------"
TotValue = TotValue + Val(MEMCESAMT) + Val(MEMTAXAMT) + Val(memsur)
Print #a, Space(64) & Padl(INF(TotValue, 0), 8, " ") & Space(2) & Padl(Right(INF(TotValue, 2), 2), 3, " ")
Print #a,
Print #a,
Print #a, Space(10) & Chr(15) & Padr(Num_To_Word(TotValue), 90, " ") & Chr(18)
Print #a,
Print #a,
Print #a,
If RS2.RecordCount > 0 Then Print #a, Space(10) & "LORRY NO : " & Padr(RS2("lrno"), 15, " ")
Print #a, Space(5)
Close #a
'a = FreeFile
'Open "C:\WasteInv.bat" For Output As #a
'Print #a, "cd\"
'Print #a, "c:"
'Print #a, "cd\"
'Print #a, "type WasteInv.TXT>prn"
'Close #a
'RPTV.txtfile = "C:\WasteInv.TXT"
'RPTV.Batfile = "C:\WasteInv.bat"
a = FreeFile
Call KALBATPROCESS("WasteInv")

End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Form_Load()
Set DB = New Connection
DB.CursorLocation = adUseClient
DB.Provider = "msdatashape"
DB.Open connectstring
Set Rs = New Recordset
Rs.Open "Select distinct inv_no inv from IG_INVDT where product_code like 'W%'", DB, adOpenStatic, adLockReadOnly
Set DataCombo1.RowSource = Rs
DataCombo1.ListField = "inv"
If Not Rs.EOF Then
    DataCombo1.Text = Rs(0)
End If
End Sub

