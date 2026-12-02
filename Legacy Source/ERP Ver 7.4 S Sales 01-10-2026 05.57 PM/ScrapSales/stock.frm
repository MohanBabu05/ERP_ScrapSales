VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form frmstk 
   Caption         =   "Stock statement"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form4"
   MDIChild        =   -1  'True
   ScaleHeight     =   11055
   ScaleWidth      =   20370
   WindowState     =   2  'Maximized
   Begin VB.ComboBox Combo2 
      Height          =   315
      Left            =   5910
      TabIndex        =   6
      Text            =   "Combo2"
      Top             =   4560
      Width           =   3615
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      Left            =   5910
      TabIndex        =   5
      Text            =   "Combo1"
      Top             =   4080
      Width           =   3615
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
      Left            =   5910
      TabIndex        =   0
      Top             =   5280
      Width           =   1095
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Exit"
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
      Left            =   7320
      TabIndex        =   1
      Top             =   5280
      Width           =   1095
   End
   Begin Crystal.CrystalReport CR1 
      Left            =   2400
      Top             =   7080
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
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   375
      Left            =   5910
      TabIndex        =   2
      Top             =   3600
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   661
      _Version        =   393216
      Format          =   220987393
      CurrentDate     =   39263
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   375
      Left            =   5910
      TabIndex        =   9
      Top             =   3150
      Visible         =   0   'False
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   661
      _Version        =   393216
      Format          =   220987393
      CurrentDate     =   39263
   End
   Begin VB.Label Label5 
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
      Left            =   4350
      TabIndex        =   10
      Top             =   3180
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label Label4 
      Caption         =   "To Item"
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
      Left            =   4350
      TabIndex        =   8
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "From Item"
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
      Left            =   4350
      TabIndex        =   7
      Top             =   4080
      Width           =   1335
   End
   Begin VB.Shape Shape1 
      Height          =   3855
      Left            =   3240
      Top             =   2520
      Width           =   7095
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "Stock Statement"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   375
      Left            =   3240
      TabIndex        =   4
      Top             =   2520
      Width           =   7095
   End
   Begin VB.Label Label2 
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
      Height          =   255
      Left            =   4350
      TabIndex        =   3
      Top             =   3630
      Width           =   1215
   End
End
Attribute VB_Name = "frmstk"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DB As Connection
Dim Rs As Recordset, rs1 As Recordset, RS2 As Recordset
Dim s1
Dim s2


Private Sub Command1_Click()

    s1 = Right(Combo1.Text, 6)
    s2 = Right(Combo2.Text, 6)

    DB.Execute "Delete from stkscrp"
    'db.Execute "insert into scrprecpt select distinct a.recptno,a.recptdt,a.depcode,c.depname,b.scrdesc,b.uom,sum(b.qty) from ig_wrechd a,ig_wrecdt b,in_dep c where a.divcode='" & divcode & "' and a.recptdt>='" & Format(DTPicker1.value, "yyyy-mm-dd") & "' and a.recptdt<='" & Format(DTPicker2.value, "yyyy-mm-dd") & "' and a.divcode=b.divcode and a.recptno=b.recptno and a.recptdt=b.recptdt  and a.depcode=c.depcode group by a.recptno,a.recptdt,a.depcode,c.depname,b.scrdesc,b.uom"

   If Repindex = 3 Then
   
        Dim CryCls_ScrapSales_stock As New clsCrystal
        Set CryCls_ScrapSales_stock.cryRept = Cry_Stockondate 'Cry_ScrapSales_ScrapInvoice
        CryCls_ScrapSales_stock.CrystalPrint
        
        CR1.Reset
        CR1.Connect = connectstring
        CR1.ReportFileName = KALFOLDERDATA & "ScrapSales.rpt"
 
                
        CR1.ParameterFields(0) = "@DivCode; " & divcode
        CR1.ParameterFields(1) = "@yfdate; " & Format(yfdate, "yyyy-mm-dd")
        CR1.ParameterFields(2) = "@yldate; " & Format(yldate, "yyyy-mm-dd")
        
        CR1.ParameterFields(3) = "@pdate; " & Format(DTPicker1.value, "yyyy-mm-dd")
        CR1.ParameterFields(4) = "@fItem; " & s1
        CR1.ParameterFields(5) = "@TItem; " & s2
                'CrystalReport1.SelectionFormula = "{PO_PRH.PRDATE} = DATE(" & Val(Year(docdt)) & "," & Val(Month(docdt)) & "," & Val(Day(docdt)) & ")  and {PO_PRH.PRNO} >=" & FromPRNO & " and {PO_PRH.PRNO} <=" & ToPRNO & "  and {PO_PRH.DIVCODE}='" & divcode & "'"
        CR1.WindowShowPrintSetupBtn = True
        CR1.WindowShowSearchBtn = True
        CR1.WindowState = crptMaximized
                
        SendKeys "{ENTER}"
        SendKeys "{ENTER}"
        SendKeys "{ENTER}"
        SendKeys "{ENTER}"
        CR1.Action = 1
        CR1.PrinterCopies = 1
        Screen.MousePointer = 0
   
   Exit Sub
   End If


    If Repindex = 1 Then
    
        DB.Execute "insert into stkscrp (scrtyp,scrdesc,uom,op,rec1,iss1,clos,ajt1) SELECT X.SCRTYP,x.scrdesc,x.UOM,(SUM(X.REC)+sum(ajt))-SUM(X.ISS) AS OP,SUM(X.REC1) AS REC1,SUM(X.iss1) AS iss1,(SUM(X.REC)+sum(ajt)+SUM(X.REC1)+sum(ajt1))-(SUM(X.ISS)+SUM(X.iss1)) AS CLOS,sum(ajt1) as Ajt FROM " & _
                    " (SELECT B.SCRTYP,c.scrdesc,c.UOM,SUM(isnull(B.QTY,0)) AS REC,0 AS ISS,0 AS REC1,0 AS iss1,0 as Ajt,0 as Ajt1 FROM IG_WRECDT B,IG_SCRAPTYPE C WHERE B.divcode = C.divcode and B.DIVCODE =  '" & divcode & "' AND B.RECPTDT < '" & Format(DTPicker1.value, "yyyy-mm-dd") & "' AND C.SCRTYP >= '" & s1 & "' AND C.SCRTYP<=  '" & s2 & "' AND B.SCRTYP=C.SCRTYP and B.qty>0 GROUP BY B.SCRTYP " & _
                    " Union All select PROD_CODE,c.scrdesc,c.UOM,0 AS REC,sum(b.qty) AS ISS,0 AS REC1,0 AS iss1,0 as Ajt,0 as Ajt1 from ig_winvhd a,ig_winvdt b,IG_SCRAPTYPE C WHERE a.divcode = b.divcode and a.inv_type=b.inv_type and a.divcode = c.divcode and a.divcode ='" & divcode & "' and A.INVONO=B.INVONO AND a.invdt<'" & Format(DTPicker1.value, "yyyy-mm-dd") & "'  AND B.PROD_CODE=C.SCRTYP AND  C.SCRTYP >= '" & s1 & "' AND C.SCRTYP<= '" & s2 & "' GROUP BY PROD_CODE " & _
                    " Union All SELECT B.SCRTYP,c.scrdesc,c.UOM,0 AS REC,0 AS ISS,SUM(isnull(B.QTY,0)) AS REC1,0 AS iss1,0 as Ajt,0 as Ajt1 FROM IG_WRECDT B,IG_SCRAPTYPE C WHERE B.divcode = C.divcode and B.DIVCODE =  '" & divcode & "' AND B.RECPTDT = '" & Format(DTPicker1.value, "yyyy-mm-dd") & "'  AND C.SCRTYP >= '" & s1 & "' AND C.SCRTYP<=  '" & s2 & "' AND B.SCRTYP=C.SCRTYP and B.qty>0 GROUP BY B.SCRTYP " & _
                    " Union All select PROD_CODE,c.scrdesc,c.UOM,0 AS REC,0 AS ISS,0 AS REC1,sum(b.qty) as iss1,0 as Ajt,0 as Ajt1 from ig_winvhd a,ig_winvdt b,IG_SCRAPTYPE C WHERE a.divcode = b.divcode and a.inv_type=b.inv_type and a.divcode = c.divcode and a.divcode ='" & divcode & "' and A.INVONO=B.INVONO AND a.invdt='" & Format(DTPicker1.value, "yyyy-mm-dd") & "'  AND B.PROD_CODE=C.SCRTYP AND  C.SCRTYP >= '" & s1 & "' AND C.SCRTYP<= '" & s2 & "' GROUP BY PROD_CODE " & _
                    " Union All SELECT B.Scrap,c.scrdesc,c.UOM,0 AS REC,0 AS ISS,0 AS REC1,0 AS iss1,sum(qty) as Ajt,0 as Ajt1 FROM ig_wadustment B,IG_SCRAPTYPE C WHERE B.divcode = C.divcode and B.DIVCODE =  '" & divcode & "'  AND B.date < '" & Format(DTPicker1.value, "yyyy-mm-dd") & "' AND C.SCRTYP >= '" & s1 & "' AND C.SCRTYP<=  '" & s2 & "' AND B.Scrap=C.SCRTYP and B.qty>0 GROUP BY B.Scrap " & _
                    " Union All SELECT B.Scrap,c.scrdesc,c.UOM,0 AS REC,0 AS ISS,0 AS REC1,0 AS iss1,0 as Ajt,sum(qty) as Ajt1 FROM ig_wadustment B,IG_SCRAPTYPE C WHERE B.divcode = C.divcode and B.DIVCODE =  '" & divcode & "'  AND B.date = '" & Format(DTPicker1.value, "yyyy-mm-dd") & "' AND C.SCRTYP >= '" & s1 & "' AND C.SCRTYP<=  '" & s2 & "' AND B.Scrap=C.SCRTYP and B.qty>0 GROUP BY B.Scrap " & _
                    ") X GROUP BY X.SCRTYP,x.UOM ORDER BY X.SCRTYP"
    Else
'        db.Execute "insert into stkscrp (scrtyp,scrdesc,uom,op,rec1,iss1,clos,ajt1) SELECT X.SCRTYP,x.scrdesc,x.UOM,(SUM(X.REC)+sum(ajt))-SUM(X.ISS) AS OP,SUM(X.REC1) AS REC1,SUM(X.iss1) AS iss1,(SUM(X.REC)+sum(ajt)+SUM(X.REC1)+sum(ajt1))-(SUM(X.ISS)+SUM(X.iss1)) AS CLOS,sum(ajt1) as Ajt FROM " & _
'                    " (SELECT B.SCRTYP,c.scrdesc,c.UOM,SUM(isnull(B.QTY,0)) AS REC,0 AS ISS,0 AS REC1,0 AS iss1,0 as Ajt,0 as Ajt1 FROM IG_WRECDT B inner join IG_SCRAPTYPE C on B.divcode = C.divcode  AND B.SCRTYP=C.SCRTYP where  B.DIVCODE =  '" & divcode & "' AND B.RECPTDT < '" & Format(DTPicker2.value, "yyyy-mm-dd") & "' AND C.SCRTYP >= '" & s1 & "' AND C.SCRTYP<=  '" & s2 & "' and B.qty>0 GROUP BY B.SCRTYP,c.scrdesc,c.UOM " & _
'                    " Union All select PROD_CODE,c.scrdesc,c.UOM,0 AS REC,sum(b.qty) AS ISS,0 AS REC1,0 AS iss1,0 as Ajt,0 as Ajt1 from ig_winvhd a  inner join ig_winvdt b on a.divcode = b.divcode and  A.INVONO=B.INVONO and a.inv_type=b.inv_type inner join IG_SCRAPTYPE C on  b.divcode = c.divcode AND B.PROD_CODE=C.SCRTYP   WHERE a.DIVCODE =  '" & divcode & "' AND a.invdt<'" & Format(DTPicker2.value, "yyyy-mm-dd") & "' AND  C.SCRTYP >= '" & s1 & "' AND C.SCRTYP<= '" & s2 & "' GROUP BY PROD_CODE,c.scrdesc,c.UOM " & _
'                    " Union All SELECT B.SCRTYP,c.scrdesc,c.UOM,0 AS REC,0 AS ISS,SUM(isnull(B.QTY,0)) AS REC1,0 AS iss1,0 as Ajt,0 as Ajt1 FROM IG_WRECDT B inner join IG_SCRAPTYPE C on  B.divcode = C.divcode  AND B.SCRTYP=C.SCRTYP  WHERE  B.DIVCODE =  '" & divcode & "' AND B.RECPTDT Between '" & Format(DTPicker2.value, "yyyy-mm-dd") & "' and '" & Format(DTPicker1.value, "yyyy-mm-dd") & "'  AND C.SCRTYP >= '" & s1 & "' AND C.SCRTYP<=  '" & s2 & "' and B.qty>0 GROUP BY B.SCRTYP,c.scrdesc,c.UOM " & _
'                    " Union All select PROD_CODE,c.scrdesc,c.UOM,0 AS REC,0 AS ISS,0 AS REC1,sum(b.qty) as iss1,0 as Ajt,0 as Ajt1 from ig_winvhd a  inner join ig_winvdt b on a.divcode = b.divcode and  A.INVONO=B.INVONO and a.inv_type=b.inv_type inner join IG_SCRAPTYPE C on  b.divcode = c.divcode AND B.PROD_CODE=C.SCRTYP   WHERE  a.divcode ='" & divcode & "' and  a.invdt Between '" & Format(DTPicker2.value, "yyyy-mm-dd") & "' and '" & Format(DTPicker1.value, "yyyy-mm-dd") & "' AND C.SCRTYP >= '" & s1 & "' AND C.SCRTYP<= '" & s2 & "' GROUP BY PROD_CODE,c.scrdesc,c.UOM " & _
'                    " Union All SELECT B.Scrap,c.scrdesc,c.UOM,0 AS REC,0 AS ISS,0 AS REC1,0 AS iss1,sum(qty) as Ajt,0 as Ajt1 FROM ig_wadustment B inner join IG_SCRAPTYPE C on  B.divcode = C.divcode  AND B.Scrap=C.SCRTYP WHERE B.DIVCODE =  '" & divcode & "'  AND B.date < '" & Format(DTPicker2.value, "yyyy-mm-dd") & "' AND C.SCRTYP >= '" & s1 & "' AND C.SCRTYP<=  '" & s2 & "' AND B.Scrap=C.SCRTYP and B.qty>0 GROUP BY B.Scrap,c.scrdesc,c.UOM " & _
'                    " Union All SELECT B.Scrap,c.scrdesc,c.UOM,0 AS REC,0 AS ISS,0 AS REC1,0 AS iss1,0 as Ajt,sum(qty) as Ajt1 FROM ig_wadustment B inner join IG_SCRAPTYPE C on  B.divcode = C.divcode  AND B.Scrap=C.SCRTYP   WHERE   B.DIVCODE =  '" & divcode & "'  AND B.date Between '" & Format(DTPicker2.value, "yyyy-mm-dd") & "' and '" & Format(DTPicker1.value, "yyyy-mm-dd") & "' AND C.SCRTYP >= '" & s1 & "' AND C.SCRTYP<=  '" & s2 & "' AND B.Scrap=C.SCRTYP and B.qty>0 GROUP BY B.Scrap,c.scrdesc,c.UOM " & _
'                    ") X GROUP BY X.SCRTYP,x.scrdesc,x.UOM ORDER BY X.SCRTYP"
        DB.CommandTimeout = 2000
        DB.Execute "exec KSP_ScrapStockStatment '" & divcode & "', '" & Format(DTPicker2.value, "yyyy-mm-dd") & "' , '" & Format(DTPicker1.value, "yyyy-mm-dd") & "','" & s1 & "', '" & s2 & "' "
    
    End If

    Set Rs = New Recordset
    Rs.Open "select * from stkscrp", DB, adOpenStatic
    
    If Rs.EOF Then
        MsgBox "No Records Found", vbInformation, head
        Exit Sub
    Else

    Set rs1 = New Recordset
    rs1.Open "select  ISNULL(DIV_PRINTNAME,divname) as divname,isnull(DIV_UNITNAME,'') unit  from pp_divmas where divcode='" & divcode & "'", DB, adOpenStatic
     Set DB = New Connection
    DB.Open connectstring
       Dim Cry_Scrapsalesreceipt As New clsCrystal
    If Repindex = 2 Then
        
        Set Cry_Scrapsalesreceipt.cryRept = Cry_StockStatement
        Cry_Scrapsalesreceipt.CrystalPrint
    Else
     
        Set Cry_Scrapsalesreceipt.cryRept = Cry_StockStatement
        Cry_Scrapsalesreceipt.CrystalPrint
    End If
    CR1.Reset
    CR1.Connect = connectstring
    CR1.ReportFileName = KALFOLDERDATA & "ScrapSales.rpt"
    If Repindex = 1 Then
        mrpname = "Stock Statement as on " & Format(DTPicker1.value, "dd/mm/yy") & "'"
    Else
        mrpname = "Stock Statement from " & Format(DTPicker2.value, "dd/mm/yy") & " to " & Format(DTPicker1.value, "dd/mm/yy")
    End If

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
    
    
'    CR1.Connect = ConnectionString
'    CR1.ReportFileName = Mid$(App.Path, 1, InStrRev(App.Path, "\", Len(App.Path))) & "Report\" & "scrapsales\stkscrap.rpt"

'    CR1.Formulas(1) = "div='" & rs1(0).value & "'"
'    CR1.WindowState = 2
'    CR1.WindowParentHandle = MDIInvg.hWnd
'    CR1.Action = 1
    
End If

End Sub

Private Sub Command2_Click()
Unload Me
End Sub
Private Sub Form_Load()

    Set DB = New Connection
    DB.CursorLocation = adUseClient
    DB.Open "PROVIDER=MSDataShape;" & connectstring
    DTPicker1.value = Format(Date, "DD/MM/YYYY")
    DTPicker1.MinDate = yfdate
    DTPicker1.MaxDate = pdate
    DTPicker2.MinDate = yfdate
    DTPicker2.MaxDate = Format(pdate, "DD/MM/YYYY")

    Set Rs = New Recordset
    Rs.Open "select * from ig_scraptype where divcode='" & divcode & "' order by scrtyp", DB, adOpenStatic
 
    If Rs.RecordCount > 0 Then
         Do While Not Rs.EOF
            Combo1.AddItem Rs(2).value & "-" & Rs(1).value
            Combo2.AddItem Rs(2).value & "-" & Rs(1).value
            Rs.MoveNext
        Loop
            Rs.MoveFirst
            Combo1.Text = Rs(2).value & "-" & Rs(1).value
            Rs.MoveLast
            Combo2.Text = Rs(2).value & "-" & Rs(1).value
    Else
        Combo1.Text = ""
        Combo2.Text = ""
    End If
      
   If Repindex = 2 Then
        Label5.Caption = "From Date"
        Label2.Caption = "To Date"
        Label5.Visible = True
        DTPicker2.Visible = True
        DTPicker2.value = mfdate
        DTPicker1.value = pdate
        DTPicker1.MinDate = yfdate
        DTPicker1.MaxDate = pdate
        DTPicker2.MinDate = yfdate
        DTPicker2.MaxDate = pdate
        
   End If
   
   
    If Repindex = 3 Then
        Label5.Caption = "Date"
        Label2.Caption = "Date"
        Label2.Visible = True
        Label5.Visible = False
        DTPicker2.Visible = False
        DTPicker2.value = mfdate
        DTPicker1.value = pdate
        DTPicker1.MinDate = yfdate
        DTPicker1.MaxDate = pdate
        DTPicker2.MinDate = yfdate
        DTPicker2.MaxDate = pdate
        Me.Caption = "Stock on Date"
        Label1.Caption = "Stock on Date"
        Command1.Caption = "Crystal"
   End If
      
End Sub


