VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form DailyStockReport 
   Caption         =   "Vat Report"
   ClientHeight    =   8085
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9015
   LinkTopic       =   "Form4"
   MDIChild        =   -1  'True
   ScaleHeight     =   8085
   ScaleWidth      =   9015
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame1 
      Height          =   2685
      Left            =   2730
      TabIndex        =   0
      Top             =   3060
      Width           =   4455
      Begin VB.TextBox Text1 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   2160
         TabIndex        =   9
         Top             =   1200
         Width           =   1755
      End
      Begin VB.CommandButton cmdreport 
         Caption         =   "Report"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   1875
         TabIndex        =   3
         Top             =   1800
         Width           =   975
      End
      Begin VB.CommandButton cmdexit 
         Caption         =   "Exit"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   2955
         TabIndex        =   2
         Top             =   1800
         Width           =   975
      End
      Begin VB.ComboBox cmbstate 
         Height          =   315
         ItemData        =   "DailyStockReport.frx":0000
         Left            =   2160
         List            =   "DailyStockReport.frx":000D
         TabIndex        =   1
         Text            =   "A-All"
         Top             =   840
         Visible         =   0   'False
         Width           =   1785
      End
      Begin MSComCtl2.DTPicker DTFROMDATE 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "mmm-yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   3
         EndProperty
         Height          =   315
         Left            =   2145
         TabIndex        =   4
         Top             =   450
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MMM-yyyy"
         Format          =   68812803
         CurrentDate     =   39515
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Commodity Code"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   315
         Left            =   375
         TabIndex        =   8
         Top             =   1230
         Width           =   1875
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "       D a t e"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   315
         Left            =   360
         TabIndex        =   6
         Top             =   465
         Width           =   1845
      End
      Begin VB.Label lblpur 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Type of Purchase"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   315
         Left            =   360
         TabIndex        =   5
         Top             =   840
         Visible         =   0   'False
         Width           =   1875
      End
   End
   Begin Crystal.CrystalReport CrystalRep 
      Left            =   10890
      Top             =   3525
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin VB.Label heading 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "SALES REPORT"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   330
      Left            =   2160
      TabIndex        =   7
      Top             =   2400
      Width           =   5445
   End
   Begin VB.Shape Shape1 
      BorderColor     =   &H00C00000&
      BorderWidth     =   2
      Height          =   3135
      Left            =   2430
      Top             =   2910
      Width           =   5565
   End
End
Attribute VB_Name = "DailyStockReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Sql As String
Dim pg As Integer
Dim divname As String
Public SalesType As String
Dim a As Integer
Dim commcode  As String
Private Sub Purchase_Repold()
On Error GoTo err1
Dim rs As New ADODB.Recordset
Dim cnt As Integer
Dim Sno As Integer
Dim RPTV As ReportView
Dim DB As Connection
Dim RsDiv As New ADODB.Recordset
Set DB = New Connection
DB.Open connectstring
   
   If RsDiv.State = 1 Then RsDiv.Close
    RsDiv.Open " select DIVNAME from PP_DIVMAS WHERE DIVCODE='" & divcode & "'", DB, adOpenKeyset, adLockReadOnly
    
    If RsDiv.EOF = False Then
        divname = RsDiv!divname & ""
    End If
        
    QueryCat " SELECT m.slname,isnull(m.tinno,'') tinno,isnull(b.commcode,'') commcode, sum(b.value) matvalue,b.taxper,sum(b.taxamt) taxamt,category=case when b.taxper>0 then 'F' else 'E' end  FROM  ig_yarnbill_hd a"
    QueryCat " left outer join"
    QueryCat " ( SELECT  TAXPER,docNO,mas.DIVCODE,isnull(it.commcode,'') commcode, SUM(VALUE) VALUE,SUM(TAXAMT) TAXAMT FROM ig_yarnbill_dt mas"
    QueryCat " left outer join ig_product det on det.divcode=mas.divcode and det.product_code=mas.countcode"
    QueryCat " left outer join ig_producttype it on it.product_type=det.product_type"
    QueryCat " GROUP BY docNO,TAXPER,mas.DIVCODE,isnull(commcode,'')) b on b.divcode=a.divcode and a.docno=b.docno"
    QueryCat " left outer join fa_slmas m on m.slcode=a.slcode"
    QueryCat " where a.divcode='" & divcode & "' and month(docdt)='" & Format(Month(DTFROMDATE.value), "00") & "' and year(docdt)='" & Format(Year(DTFROMDATE.value), "0000") & "' AND docdt BETWEEN '" & Format(yfdate, "DD-MMM-YYYY") & "' AND '" & Format(yldate, "DD-MMM-YYYY") & "' "
    QueryCat " group by m.slname,isnull(m.tinno,'') ,b.taxper,isnull(b.commcode,'')"
    QueryCat " order by commcode asc,taxper asc,slname asc", Sql


    If rs.State = 1 Then rs.Close
    rs.Open Sql, DB, adOpenKeyset, adLockReadOnly
    
    If rs.EOF = True Then
        MsgBox "No Record Found"
        Exit Sub
    End If
    
    Set RPTV = New Report.ReportView
    Close
    Close #a
    a = FreeFile
    'Open "C:\PURINV.TXT" For Output As #a
     Open KALFOLDERDATA & "\PURINV.TXT" For Output As #a
    Sno = 0
    cnt = 0
    pg = 1
    PURheaderOLD
    
    While Not rs.EOF
        Sno = Sno + 1
        cnt = cnt + 1
        Print #a, Space(5) + Padr(Sno, 3, " ") + Space(1) + Padr(rs!slname, 20, " ") + Space(1) + Padr(rs!TINNO, 15, " ") + Space(1) + Padr(rs!commcode, 5, " ") + Space(1) + Padl(Format(rs!matvalue, "#.00"), 12, " ") + Space(1) + Padl(Format(rs!taxper, "#.00"), 4, " ") + Space(1) + Padl(Format(rs!TaxAmt, "#.00"), 7, " ") + Space(1) + Padr(rs!Category, 1, " ")
        
        If cnt > 60 Then
            PURFOOTEROLD
            Print #a, Chr(12)
            pg = pg + 1
            PURheaderOLD
        End If
        rs.MoveNext
    Wend
    
    PURFOOTEROLD
    Print #a, Chr(12)
    
    'a = FreeFile
     Close #a
    'Open "C:\PURINV.BAT" For Output As #a
'    Print #a, "CD\"
'    Print #a, "C:"
'    Print #a, "CD\"
'    Print #a, "type PURINV.TXT> PRN"
'    Close
'    RPTV.txtfile = "C:\PURINV.TXT"
'    RPTV.Batfile = "C:\PURINV.BAT"
     a = FreeFile
     Call KALBATPROCESS("PURINV")

Exit Sub
err1:
    If Err.Number = 3021 Then
        MsgBox "ERROR", vbInformation, head
        Close
        Exit Sub
    End If

End Sub
Private Sub Purheader()
On Error GoTo header_Error
    Print #a,
    Print #a, Chr(18) & Space(3) & Chr(27) & "E" & CENTRE(divname, 132, " ")
    Print #a,
    Print #a, Chr(18) & Space(3); CENTRE("ANNEXURE - I : YARN PURCHASE ", 132, " ")
    Print #a,
    Print #a, Space(3) + Padr("DETAILS OF PURCHASES/RECEIPTS DURING THE MONTH " + UCase(Format(DTFROMDATE.value, "MMM-yyyy")), 80, " ") & Space(10) & Padl("Dt: " & Format(Now, "dd/mm/yyyy") & Space(3) & "Pg. No.: " + CStr(pg), 42, " ") + Chr(27) & "F"
    
    Print #a, Space(3) + String(132, "-")
    Print #a, Space(3) + Chr(27) & "E" + Padl("S.No", 4, " ") + Space(1) + Padr("Name of the Seller", 44, " ") + Space(1) + Padr("Seller's", 12, " ") + Space(1) + Padr("Commodity", 9, " ") + Space(1) + Padl("Purchase/Receipt", 16, " ") + Space(1) + Padl("Rate of", 8, " ") + Space(1) + Padl("VAT/CST", 14, " ") + Space(1) + Padr("Category", 8, " ") + Space(1) + Padr("Division", 10, " ")
    Print #a, Space(3) + Padl(" ", 4, " ") + Space(1) + Padr(" ", 44, " ") + Space(1) + Padr("TIN NO", 12, " ") + Space(1) + Padr("Code", 9, " ") + Space(1) + Padl("Value (Rs.)", 16, " ") + Space(1) + Padl("Tax", 8, " ") + Space(1) + Padl("Paid (Rs.)", 14, " ") + Space(1) + Padr(" ", 8, " ") + Space(1) + Padr(" ", 10, " ") + Chr(27) & "F"
    Print #a, Space(3) + String(132, "-")
    cnt = cnt + 10
Exit Sub
header_Error:
    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure header of Form Area", vbInformation, head

End Sub

Private Sub Purchase_Rep()

On Error GoTo err1

Dim rs As New ADODB.Recordset
Dim cnt As Integer
Dim Sno As Integer
Dim RPTV As ReportView
Dim Strvalue As String
Dim gDblVat As Double
Dim gDblCst As Double

    Dim StrTaxper, Strcat As String
    Dim Dblvalue As Double
    Dim DblTAxamt As Double

Dim DB As Connection
Dim RsDiv As New ADODB.Recordset
Dim Gtax As Double, Gvalue As Double
Dim Strstate As String
Set DB = New Connection
DB.Open connectstring
   
   If RsDiv.State = 1 Then RsDiv.Close
    RsDiv.Open " select DIVNAME from PP_DIVMAS WHERE DIVCODE='" & divcode & "'", DB, adOpenKeyset, adLockReadOnly
    
    If RsDiv.EOF = False Then
        divname = RsDiv!divname & ""
    End If
    
If Left(cmbstate.Text, 1) = "R" Then
    Strstate = " and isnull(m.state_code,'n') in( select state_code from pp_divmas where divcode='" & divcode & "') "
ElseIf Left(cmbstate.Text, 1) = "I" Then
    Strstate = " and isnull(m.state_code,'n') not in( select state_code from pp_divmas where divcode='" & divcode & "') "
Else
    Strstate = ""
End If
       
    QueryCat " SELECT m.slname,div.abbr division,isnull(m.tinno,'') tinno,isnull(it1.comm_code,'') commcode, sum(b.value) matvalue,b.taxper,sum(b.taxamt) taxamt,category=case when ISNULL(DIV.STATE_CODE,'N')<>ISNULL(M.STATE_CODE,'N') then 'O' else 'R' end FROM ig_yarnbill_hd a"
    QueryCat " left outer join"
    QueryCat " ( SELECT  TAXPER,mas.docno,mas.DIVCODE,isnull(it.commcode,'') commcode, (SUM(isnull(VALUE,0))-sum(isnull(disamt,0))+sum(isnull(mas.bedamt,0))+sum(isnull(mas.educessamt,0))+sum(isnull(mas.hscessamount,0))+sum(isnull(mas.cess_amt,0)) ) VALUE,SUM(TAXAMT) TAXAMT FROM ig_yarnbill_dt mas"
    QueryCat " left outer join ig_product det on det.divcode=mas.divcode and det.product_code=mas.countcode"
    QueryCat " left outer join ig_producttype it on it.product_type=det.product_type"
    QueryCat " GROUP BY docNO,TAXPER,mas.DIVCODE,isnull(commcode,'')) b on b.divcode=a.divcode and a.docno=b.docno"
    QueryCat " left outer join fa_slmas m on m.slcode=a.slcode left outer Join ig_param it1 on a.divcode = it1.divcode"
    QueryCat " left outer join pp_divmas div on div.divcode=a.divcode"
    QueryCat " where a.divcode='" & divcode & "' and month(docdt)='" & Format(Month(DTFROMDATE.value), "00") & "' and year(docdt)='" & Format(Year(DTFROMDATE.value), "0000") & "' AND docdt BETWEEN '" & Format(yfdate, "DD-MMM-YYYY") & "' AND '" & Format(yldate, "DD-MMM-YYYY") & "' " & Strstate & " "
    QueryCat " group by m.slname,isnull(m.tinno,'') ,b.taxper,isnull(it1.comm_code,''),div.abbr,ISNULL(DIV.STATE_CODE,'N'),ISNULL(M.STATE_CODE,'N')"
    QueryCat " order by category asc,taxper asc,commcode asc,slname asc ", Sql

    If rs.State = 1 Then rs.Close
       rs.Open Sql, DB, adOpenKeyset, adLockReadOnly
    
    If rs.EOF = True Then
        MsgBox "No Record Found"
        Exit Sub
    End If
    
    Set RPTV = New Report.ReportView
    Close
    Close #a
    a = FreeFile
    'Open "C:\PURINV.TXT" For Output As #a
     Open KALFOLDERDATA & "\PURINV.TXT" For Output As #a
    Sno = 0
    cnt = 0
    pg = 1
    Purheader
    Gtax = 0: Gvalue = 0
    StrTaxper = "": Strcat = ""
    Dblvalue = 0: DblTAxamt = 0
    
    While Not rs.EOF
        
        Sno = Sno + 1
            
            If cnt + 4 >= 65 Then
                STFOOTER
                Print #a, Chr(12)
                cnt = 0
                pg = pg + 1
                Purheader
            End If
            
        If (StrTaxper <> rs!taxper Or Strcat <> rs!Category) And Sno > 1 Then
            Print #a, Space(3) + String(132, "-")
            Print #a, Space(3) + Space(50) + Chr(27) & "E" + Padr("Sub Total", 23, " ") + Padl(INF(Dblvalue, 2), 16, " ") + Space(1) + Space(9) + Padl(IIf(DblTAxamt <> 0, INF(DblTAxamt, 2), Format(DblTAxamt, "#0.00")), 14, " ") + Space(20) + Chr(27) & "F"
            Print #a, Space(3) + String(132, "-")
            Dblvalue = 0: DblTAxamt = 0
            cnt = cnt + 3
        End If
                
        Print #a, Space(3) + Padl(Sno, 4, " ") + Space(1) + Padr(Left(rs!slname, 44), 44, " ") + Space(1) + Padr(rs!TINNO, 12, " ") + Space(1) + Padr(rs!commcode, 9, " ") + Space(1) + Padl(INF(rs!matvalue, 2), 16, " ") + Space(1) + Padl(Format(rs!taxper, "#0.00"), 8, " ") + Space(1) + Padl(IIf(rs!TaxAmt <> 0, INF(rs!TaxAmt, 2), Format(rs!TaxAmt, "#0.00")), 14, " ") + Space(4) + Padr(rs!Category, 5, " ") + Space(1) + Padr(rs!division, 10, " ")
        cnt = cnt + 1
        
        Dblvalue = Dblvalue + rs!matvalue
        DblTAxamt = DblTAxamt + rs!TaxAmt
        Gtax = Gtax + rs!TaxAmt
        Gvalue = Gvalue + rs!matvalue
        StrTaxper = rs!taxper
        Strcat = rs!Category
        rs.MoveNext
    Wend
    
           If cnt + 4 >= 65 Then
                STFOOTER
                Print #a, Chr(12)
                cnt = 0
                pg = pg + 1
                Purheader
            End If
            
    If (Dblvalue > 0 Or DblTAxamt > 0) And Sno > 1 Then
       Print #a, Space(3) + String(132, "-")
       Print #a, Space(3) + Space(50) + Chr(27) & "E" + Padr("Sub Total", 23, " ") + Padl(INF(Dblvalue, 2), 16, " ") + Space(1) + Space(9) + Padl(IIf(DblTAxamt <> 0, INF(DblTAxamt, 2), Format(DblTAxamt, "#0.00")), 14, " ") + Space(20) + Chr(27) & "F"
       cnt = cnt + 2
    End If
    
    Print #a, Space(3) + String(132, "-")
    Print #a, Space(3) + Chr(27) & "E" + Space(50) + Padr("Grand Total", 23, " ") + Padl(INF(Gvalue, 2), 16, " ") + Space(1) + Space(9) + Padl(IIf(Gtax <> 0, INF(Gtax, 2), Format(Gtax, "#0.00")), 14, " ") + Space(20) + Chr(27) & "F"
    Print #a, Space(3) + String(132, "-")
    cnt = cnt + 3
    
    QueryCat " SELECT  sum(b.value) matvalue,b.taxper,isnull(b.itc,'') itc,sum(b.taxamt) taxamt,category=case when ISNULL(DIV.STATE_CODE,'N')<>ISNULL(M.STATE_CODE,'N') then 'O' else 'R' end  FROM ig_yarnbill_hd a"
    QueryCat " left outer join"
    QueryCat " ( SELECT  TAXPER,isnull(t.itctaxstatus,'') itc,docNO,mas.DIVCODE,  (SUM(isnull(VALUE,0))-sum(isnull(disamt,0))+sum(isnull(mas.bedamt,0))+sum(isnull(mas.educessamt,0))+sum(isnull(mas.hscessamount,0))+sum(isnull(mas.cess_amt,0))) VALUE,SUM(TAXAMT) TAXAMT FROM ig_yarnbill_dt mas"
    QueryCat " left outer join ig_product det on det.divcode=mas.divcode and det.product_code=mas.countcode"
    QueryCat " left outer join ig_producttype it on it.product_type=det.product_type"
    QueryCat " left outer join ig_tax t on t.tax_code=mas.taxcode"
    QueryCat " GROUP BY docNO,TAXPER,mas.DIVCODE,isnull(t.itctaxstatus,'')) as b on b.divcode=a.divcode and a.docno=b.docno"
    QueryCat " left outer join fa_slmas m on m.slcode=a.slcode"
    QueryCat " left outer join pp_divmas div on div.divcode=a.divcode"
    QueryCat " where a.divcode='" & divcode & "' and month(docdt)='" & Format(Month(DTFROMDATE.value), "00") & "' and year(docdt)='" & Format(Year(DTFROMDATE.value), "0000") & "' AND Docdt BETWEEN '" & Format(yfdate, "DD-MMM-YYYY") & "' AND '" & Format(yldate, "DD-MMM-YYYY") & "' " & Strstate & " "
    QueryCat " group by taxper,isnull(b.itc,''),ISNULL(DIV.STATE_CODE,'N'),ISNULL(M.STATE_CODE,'N')"
    QueryCat " order by category,taxper asc", Sql

    If rs.State = 1 Then rs.Close
    rs.Open Sql, DB, adOpenKeyset, adLockReadOnly
    
    Sno = 0
    Gtax = 0: Gvalue = 0
    
    If (rs.RecordCount * 2 + cnt + 10) >= 65 Then
        Print #a, Chr(12)
        cnt = 0
     End If
    
    Print #a,
    Print #a,
    Print #a, Space(28) + Space(3) + String(79, "-")
    Print #a, Space(28) + Space(3) + Chr(27) & "E" + CENTRE("ABSTRACT", 79, " ") + Chr(27) & "F"
    STheaderABS
    gDblVat = 0: gDblCst = 0
          
     
    While Not rs.EOF
        
        Sno = Sno + 1
        
        Strvalue = ""
        
        If rs!taxper > 0 And Trim(UCase(rs!Category)) = "R" Then
            Strvalue = Padl(INF(rs!TaxAmt, 2), 16, " ") + Space(18)
            gDblVat = gDblVat + rs!TaxAmt
        ElseIf rs!taxper > 0 And Trim(UCase(rs!Category)) = "O" Then
            Strvalue = Space(18) + Padl(INF(rs!TaxAmt, 2), 16, " ") + Space(2)
            gDblCst = gDblCst + rs!TaxAmt
        Else
            Strvalue = Space(32)
        End If
        
        Print #a, Space(28) + Space(3) + Padl(Sno, 4, " ") + Space(4) + Padr(rs!Category, 6, " ") + Space(1) + Padl(Format(rs!taxper, "#0.00"), 7, " ") + Space(2) + Padl(INF(rs!matvalue, 2), 16, " ") + Space(2) + Strvalue
        Print #a,
        cnt = cnt + 2
        Gtax = Gtax + rs!TaxAmt
        Gvalue = Gvalue + rs!matvalue
        
            If cnt >= 65 Then
                Print #a, Space(28) + Space(3) + String(79, "-")
                Print #a, Chr(12)
                pg = pg + 1
                cnt = 0
                STheaderABS
            End If
            
        rs.MoveNext
        
    Wend
    
        Print #a, Space(28) + Space(3) + String(79, "-")
        Print #a, Space(28) + Space(3) + Chr(27) & "E" + Padl("Grand Total ", 22, " ") + Space(2) + Padl(INF(Gvalue, 2), 16, " ") + Space(2) + Padl(INF(gDblVat, 2), 16, " ") + Space(2) + Padl(INF(gDblCst, 2), 16, " ") + Chr(27) & "F"
        Print #a, Space(28) + Space(3) + String(79, "-")
        cnt = cnt + 3
        Print #a, Chr(12)
    Close #a
'    a = FreeFile
'    Open "C:\PURINV.BAT" For Output As #a
'    Print #a, "CD\"
'    Print #a, "C:"
'    Print #a, "CD\"
'    Print #a, "type PURINV.TXT> PRN"
'    Close
'    RPTV.txtfile = "C:\PURINV.TXT"
'    RPTV.Batfile = "C:\PURINV.BAT"
     a = FreeFile
     Call KALBATPROCESS("PURINV")
Exit Sub

err1:
    If Err.Number = 3021 Then
        MsgBox "ERROR", vbInformation, head
        Close
        Exit Sub
    End If

End Sub
Private Sub Sales_Rep()

On Error GoTo err1

Dim rs As New ADODB.Recordset
Dim cnt As Integer
Dim Sno As Integer
Dim RPTV As ReportView
Dim Strvalue As String
Dim gDblVat As Double
Dim gDblCst As Double

    Dim StrTaxper, Strcat As String
    Dim Dblvalue As Double
    Dim DblTAxamt As Double
    
    'commcode = Val(Me.Text1.Text)
    commcode = Me.Text1.Text
    
Dim DB As Connection
Dim RsDiv As New ADODB.Recordset
Dim Gtax As Double, Gvalue As Double
Set DB = New Connection
DB.Open connectstring
   
   If RsDiv.State = 1 Then RsDiv.Close
    RsDiv.Open " select DIVNAME from PP_DIVMAS WHERE DIVCODE='" & divcode & "'", DB, adOpenKeyset, adLockReadOnly
    
    If RsDiv.EOF = False Then
        divname = RsDiv!divname & ""
    End If
    
    QueryCat "SELECT  m.slname,div.abbr division,isnull(m.tinno,'') tinno, sum(b.value) matvalue,b.st_per,sum(b.taxamt) taxamt,category=case when b.st_per>0 then 'F' else 'E' end  FROM IG_winvHD a"
    QueryCat "left outer join"
    QueryCat "( SELECT  st_PER,INVONO,mas.DIVCODE,(SUM(isnull(Amount,0))+sum(isnull(mas.bed_amt,0))+sum(isnull(mas.aed_amt,0))+sum(isnull(mas.cess_amt,0))) VALUE,SUM(st_amt) TAXAMT FROM IG_WINVDT mas"
    QueryCat "left outer join ig_scraptype det on det.divcode=mas.divcode and det.scrtyp=mas.prod_code"
    QueryCat "GROUP BY INVONO,st_PER,mas.DIVCODE) b on b.divcode=a.divcode and a.invono=b.invono"
    QueryCat "left outer join fa_slmas m on m.slcode=a.Party_code"
    QueryCat "left outer join pp_divmas div on div.divcode=a.divcode"
    QueryCat " where a.divcode='" & divcode & "' and month(invdt)='" & Format(Month(DTFROMDATE.value), "00") & "' and year(invdt)='" & Format(Year(DTFROMDATE.value), "0000") & "' AND invdt BETWEEN '" & Format(yfdate, "DD-MMM-YYYY") & "' AND '" & Format(yldate, "DD-MMM-YYYY") & "' "
    QueryCat " group by m.slname,isnull(m.tinno,'') ,b.ST_per,div.abbr"
    QueryCat " order by category asc,ST_per asc,slname asc ", Sql
    
    If rs.State = 1 Then rs.Close
    rs.Open Sql, DB, adOpenKeyset, adLockReadOnly
    
    If rs.EOF = True Then
        MsgBox "No Record Found"
        Exit Sub
    End If
    
    Set RPTV = New Report.ReportView
    Close
    Close #a
    a = FreeFile
    'Open "C:\SPINV.TXT" For Output As #a
     Open KALFOLDERDATA & "\SPINV.TXT" For Output As #a
    Sno = 0
    cnt = 0
    pg = 1
    STheader
    Gtax = 0: Gvalue = 0
    StrTaxper = "": Strcat = ""
    Dblvalue = 0: DblTAxamt = 0
    
    While Not rs.EOF
        
        Sno = Sno + 1
            
            If cnt + 4 >= 65 Then
                STFOOTER
                Print #a, Chr(12)
                cnt = 0
                pg = pg + 1
                STheader
            End If
            
        If (StrTaxper <> rs!st_per Or Strcat <> rs!Category) And Sno > 1 Then
            Print #a, Space(3) + Space(50) + String(132 - 50, "-")
            Print #a, Space(3) + Space(50) + Chr(27) & "E" + Padr("Sub Total", 23, " ") + Padl(INF(Dblvalue, 2), 16, " ") + Space(1) + Space(9) + Padl(IIf(DblTAxamt <> 0, INF(DblTAxamt, 2), Format(DblTAxamt, "#0.00")), 14, " ") + Space(20) + Chr(27) & "F"
            Print #a, Space(3) + Space(50) + String(132 - 50, "-")
            Dblvalue = 0: DblTAxamt = 0
            cnt = cnt + 3
        End If
                
        Print #a, Space(3) + Padl(Sno, 4, " ") + Space(1) + Padr(Left(rs!slname, 44), 44, " ") + Space(1) + Padr(rs!TINNO, 12, " ") + Space(1) + Padr(commcode, 9, " ") + Space(1) + Padl(INF(rs!matvalue, 2), 16, " ") + Space(1) + Padl(Format(rs!st_per, "#0.00"), 8, " ") + Space(1) + Padl(IIf(rs!TaxAmt <> 0, INF(rs!TaxAmt, 2), Format(rs!TaxAmt, "#0.00")), 14, " ") + Space(4) + Padr(rs!Category, 5, " ") + Space(1) + Padr(rs!division, 10, " ")
        ' Print #a, Space(3) + Padl(sno, 4, " ") + Space(1) + Padr(Left(Rs!slname, 44), 44, " ") + Space(1) + Padr(Rs!TINNO, 12, " ") + Space(1) + Space(10) + Padl(INF(Rs!matvalue, 2), 16, " ") + Space(1) + Padl(Format(Rs!ST_per, "#0.00"), 8, " ") + Space(1) + Padl(IIf(Rs!TaxAmt <> 0, INF(Rs!TaxAmt, 2), Format(Rs!TaxAmt, "#0.00")), 14, " ") + Space(4) + Padr(Rs!Category, 5, " ") + Space(1) + Padr(Rs!division, 10, " ")
        cnt = cnt + 1
        
        Dblvalue = Dblvalue + rs!matvalue
        DblTAxamt = DblTAxamt + rs!TaxAmt
        Gtax = Gtax + rs!TaxAmt
        Gvalue = Gvalue + rs!matvalue
        StrTaxper = rs!st_per
        Strcat = rs!Category
        rs.MoveNext
    Wend
    
           If cnt + 4 >= 65 Then
                STFOOTER
                Print #a, Chr(12)
                cnt = 0
                pg = pg + 1
                STheader
            End If
            
    If Dblvalue > 0 Or DblTAxamt > 0 Then
       Print #a, Space(3) + Space(50) + String(132 - 50, "-")
       Print #a, Space(3) + Space(50) + Chr(27) & "E" + Padr("Sub Total", 23, " ") + Padl(INF(Dblvalue, 2), 16, " ") + Space(1) + Space(9) + Padl(IIf(DblTAxamt <> 0, INF(DblTAxamt, 2), Format(DblTAxamt, "#0.00")), 14, " ") + Space(20) + Chr(27) & "F"
       Print #a, Space(3) + Space(50) + String(132 - 50, "-")
       cnt = cnt + 3
    End If
    Print #a,
    Print #a, Space(3) + String(132, "-")
    Print #a, Space(3) + Chr(27) & "E" + Space(50) + Padr("Grand Total", 23, " ") + Padl(INF(Gvalue, 2), 16, " ") + Space(1) + Space(9) + Padl(IIf(Gtax <> 0, INF(Gtax, 2), Format(Gtax, "#0.00")), 14, " ") + Space(20) + Chr(27) & "F"
    Print #a, Space(3) + String(132, "-")
    cnt = cnt + 4
     QueryCat "SELECT  mas.ST_PER,(SUM(isnull(AMOUNT,0))+sum(isnull(mas.bed_amt,0))+sum(isnull(mas.aed_amt,0))) matvalue,mas.ST_per,SUM(mas.ST_AMT) TAXAMT,"
     QueryCat "cat=case when ISNULL(DIV.STATE_CODE,'N')<>ISNULL(M.STATE_CODE,'N') then 'O' else 'R' end,category=case when isnull(mas.ST_per,0)>0 then 'F' else 'E' end FROM ig_Winvdt mas"
     QueryCat "left outer join ig_Winvhd hd on hd.divcode =mas.divcode and  hd.invOno=mas.invOno"
     QueryCat "left outer join ig_scraptype det on det.divcode=mas.divcode and det.scrtyp=mas.prod_code"
     QueryCat "left outer join fa_slmas m on m.slcode=HD.PARTY_code"
     QueryCat "left outer join pp_divmas div on div.divcode=mas.divcode"
     QueryCat "where  mas.divcode='" & divcode & "' and isnull(mas.AMOUNT,0)>0  and month(INVDT)='" & Format(Month(DTFROMDATE.value), "00") & "' and year(INVDT)='" & Format(Year(DTFROMDATE.value), "0000") & "' AND INVDT BETWEEN '" & Format(yfdate, "DD-MMM-YYYY") & "' AND '" & Format(yldate, "DD-MMM-YYYY") & "' "
     QueryCat "group by mas.ST_per,ISNULL(DIV.STATE_CODE,'N'),ISNULL(M.STATE_CODE,'N')"
     QueryCat "order by mas.ST_per asc", Sql
     
     
    If rs.State = 1 Then rs.Close
    rs.Open Sql, DB, adOpenKeyset, adLockReadOnly
    
    Sno = 0
    Gtax = 0: Gvalue = 0
    
    If (rs.RecordCount * 2 + cnt + 10) >= 65 Then
        Print #a, Chr(12)
        cnt = 0
     End If
    
    Print #a,
    Print #a,
    Print #a, Space(28) + Space(3) + String(79, "-")
    Print #a, Space(28) + Space(3) + Chr(27) & "E" + CENTRE("ABSTRACT", 79, " ") + Chr(27) & "F"
    STheaderABS
    gDblVat = 0: gDblCst = 0
          
     
    While Not rs.EOF
        
        Sno = Sno + 1
        
        Strvalue = ""
        
        If rs!cat = "R" Then
            Strvalue = Padl(INF(rs!TaxAmt, 2), 16, " ") + Space(18)
            gDblVat = gDblVat + rs!TaxAmt
        ElseIf rs!cat = "O" Then
            Strvalue = Space(18) + Padl(INF(rs!TaxAmt, 2), 16, " ") + Space(2)
            gDblCst = gDblCst + rs!TaxAmt
        Else
            Strvalue = Space(32)
        End If
        
        Print #a, Space(28) + Space(3) + Padl(Sno, 4, " ") + Space(4) + Padr(rs!Category, 6, " ") + Space(1) + Padl(Format(rs!st_per, "#0.00"), 7, " ") + Space(2) + Padl(INF(rs!matvalue, 2), 16, " ") + Space(2) + Strvalue
        Print #a,
        cnt = cnt + 2
        Gtax = Gtax + rs!TaxAmt
        Gvalue = Gvalue + rs!matvalue
        
            If cnt >= 65 Then
                Print #a, Space(28) + Space(3) + String(79, "-")
                Print #a, Chr(12)
                pg = pg + 1
                cnt = 0
                STheaderABS
            End If
            
        rs.MoveNext
        
    Wend
    
        Print #a, Space(28) + Space(3) + String(79, "-")
        Print #a, Space(28) + Space(3) + Chr(27) & "E" + Padl("Grand Total ", 22, " ") + Space(2) + Padl(INF(Gvalue, 2), 16, " ") + Space(2) + Padl(INF(gDblVat, 2), 16, " ") + Space(2) + Padl(INF(gDblCst, 2), 16, " ") + Chr(27) & "F"
        Print #a, Space(28) + Space(3) + String(79, "-")
        cnt = cnt + 3
        Print #a, Chr(12)
    Close #a
'    a = FreeFile
'    Open "C:\SPINV.BAT" For Output As #a
'    Print #a, "CD\"
'    Print #a, "C:"
'    Print #a, "CD\"
'    Print #a, "type SPINV.TXT> PRN"
'    Close
'    RPTV.txtfile = "C:\SPINV.TXT"
'    RPTV.Batfile = "C:\SPINV.BAT"
     a = FreeFile
     Call KALBATPROCESS("SPINV")
Exit Sub
err1:
    If Err.Number = 3021 Then
        MsgBox "ERROR", vbInformation, head
        Close
        Exit Sub
    End If

End Sub
Private Sub Depo_Rep()

On Error GoTo err1

Dim rs As New ADODB.Recordset
Dim cnt As Integer
Dim Sno As Integer
Dim RPTV As ReportView
Dim Strvalue As String
Dim gDblVat As Double
Dim gDblCst As Double

    Dim StrTaxper, Strcat As String
    Dim Dblvalue As Double
    Dim DblTAxamt As Double

Dim DB As Connection
Dim RsDiv As New ADODB.Recordset
Dim Gtax As Double, Gvalue As Double
Set DB = New Connection
DB.Open connectstring
   
   If RsDiv.State = 1 Then RsDiv.Close
    RsDiv.Open " select DIVNAME from PP_DIVMAS WHERE DIVCODE='" & divcode & "'", DB, adOpenKeyset, adLockReadOnly
    
    If RsDiv.EOF = False Then
        divname = RsDiv!divname & ""
    End If
    
     QueryCat " SELECT  m.slname,div.abbr division,isnull(m.tinno,'') tinno,isnull(b.commcode,'') commcode, sum(isnull(b.value,0)) matvalue,b.tax_per,sum(isnull(b.taxamt,0)) taxamt,category=case when isnull(b.tax_per,0)>0 then 'F' else 'E' end  FROM ig_finvhd a"
     QueryCat " left outer join"
     QueryCat " ( SELECT  TAX_PER,INV_NO,mas.DIVCODE,isnull(it.commcode,'') commcode, (SUM(isnull(VALUE,0))+sum(isnull(mas.bed_amt,0))+sum(isnull(mas.aed_amt,0))+sum(isnull(mas.frt_amt,0))+sum(isnull(mas.charity,0))) VALUE,SUM(TAX_AMT) TAXAMT FROM ig_finvdt mas"
     QueryCat " left outer join ig_product det on det.divcode=mas.divcode and det.product_code=mas.product_code"
     QueryCat " left outer join ig_producttype it on it.product_type=det.product_type"
     QueryCat " GROUP BY INV_NO,TAX_PER,mas.DIVCODE,isnull(commcode,'')) b on b.divcode=a.divcode and a.inv_no=b.inv_no"
     QueryCat " left outer join fa_slmas m on m.slcode=a.cust_code"
     QueryCat " left outer join pp_divmas div on div.divcode=a.divcode"
     QueryCat " where a.divcode='" & divcode & "' and month(date)='" & Format(Month(DTFROMDATE.value), "00") & "' and year(date)='" & Format(Year(DTFROMDATE.value), "0000") & "' AND DATE BETWEEN '" & Format(yfdate, "DD-MMM-YYYY") & "' AND '" & Format(yldate, "DD-MMM-YYYY") & "' "
     QueryCat " group by m.slname,isnull(m.tinno,'') ,b.tax_per,isnull(b.commcode,''),div.abbr"
     QueryCat " order by category asc,tax_per asc,commcode asc,slname asc", Sql
    
    If rs.State = 1 Then rs.Close
    rs.Open Sql, DB, adOpenKeyset, adLockReadOnly
    
    If rs.EOF = True Then
        MsgBox "No Record Found"
        Exit Sub
    End If
    
    Set RPTV = New Report.ReportView
    Close
    Close #a
    a = FreeFile
   ' Open "C:\SPINV.TXT" For Output As #a
   Open KALFOLDERDATA & "\SPINV.TXT" For Output As #a
    Sno = 0
    cnt = 0
    pg = 1
    STheader
    Gtax = 0: Gvalue = 0
    StrTaxper = "": Strcat = ""
    Dblvalue = 0: DblTAxamt = 0
    
    While Not rs.EOF
        
        Sno = Sno + 1
            
            If cnt + 4 >= 65 Then
                STFOOTER
                Print #a, Chr(12)
                cnt = 0
                pg = pg + 1
                STheader
            End If
            
        If (StrTaxper <> rs!tax_per Or Strcat <> rs!Category) And Sno > 1 Then
            Print #a, Space(3) + String(132, "-")
            Print #a, Space(3) + Space(50) + Chr(27) & "E" + Padr("Sub Total", 23, " ") + Padl(INF(Dblvalue, 2), 16, " ") + Space(1) + Space(9) + Padl(IIf(DblTAxamt <> 0, INF(DblTAxamt, 2), Format(DblTAxamt, "#0.00")), 14, " ") + Space(20) + Chr(27) & "F"
            Print #a, Space(3) + String(132, "-")
            Dblvalue = 0: DblTAxamt = 0
            cnt = cnt + 3
        End If
                
        Print #a, Space(3) + Padl(Sno, 4, " ") + Space(1) + Padr(Left(rs!slname, 44), 44, " ") + Space(1) + Padr(rs!TINNO, 12, " ") + Space(1) + Padr(rs!commcode, 9, " ") + Space(1) + Padl(INF(rs!matvalue, 2), 16, " ") + Space(1) + Padl(Format(rs!tax_per, "#0.00"), 8, " ") + Space(1) + Padl(IIf(rs!TaxAmt <> 0, INF(rs!TaxAmt, 2), Format(rs!TaxAmt, "#0.00")), 14, " ") + Space(4) + Padr(rs!Category, 5, " ") + Space(1) + Padr(rs!division, 10, " ")
        cnt = cnt + 1
        
        Dblvalue = Dblvalue + rs!matvalue
        DblTAxamt = DblTAxamt + rs!TaxAmt
        Gtax = Gtax + rs!TaxAmt
        Gvalue = Gvalue + rs!matvalue
        StrTaxper = rs!tax_per
        Strcat = rs!Category
        rs.MoveNext
    Wend
    
           If cnt + 4 >= 65 Then
                STFOOTER
                Print #a, Chr(12)
                cnt = 0
                pg = pg + 1
                STheader
            End If
            
    If Dblvalue > 0 Or DblTAxamt > 0 Then
       Print #a, Space(3) + String(132, "-")
       Print #a, Space(3) + Space(50) + Chr(27) & "E" + Padr("Sub Total", 23, " ") + Padl(INF(Dblvalue, 2), 16, " ") + Space(1) + Space(9) + Padl(IIf(DblTAxamt <> 0, INF(DblTAxamt, 2), Format(DblTAxamt, "#0.00")), 14, " ") + Space(20) + Chr(27) & "F"
       cnt = cnt + 2
    End If
    
    Print #a, Space(3) + String(132, "-")
    Print #a, Space(3) + Chr(27) & "E" + Space(50) + Padr("Grand Total", 23, " ") + Padl(INF(Gvalue, 2), 16, " ") + Space(1) + Space(9) + Padl(IIf(Gtax <> 0, INF(Gtax, 2), Format(Gtax, "#0.00")), 14, " ") + Space(20) + Chr(27) & "F"
    Print #a, Space(3) + String(132, "-")
    cnt = cnt + 3
     
    QueryCat "  SELECT   sum(isnull(b.value,0)) matvalue,b.tax_per,isnull(b.itc,'') itc,sum(isnull(b.taxamt,0)) taxamt,category=case when b.tax_per>0 then 'F' else 'E' end  FROM ig_finvhd a"
    QueryCat "left outer join"
    QueryCat "( SELECT  TAX_PER,isnull(t.itctaxstatus,'') itc,INV_NO,mas.DIVCODE,  (SUM(isnull(VALUE,0))+sum(isnull(mas.bed_amt,0))+sum(isnull(mas.aed_amt,0))+sum(isnull(mas.frt_amt,0))+sum(isnull(mas.charity,0))) VALUE,SUM(TAX_AMT) TAXAMT FROM ig_finvdt mas"
    QueryCat "left outer join ig_product det on det.divcode=mas.divcode and det.product_code=mas.product_code"
    QueryCat "left outer join ig_producttype it on it.product_type=det.product_type"
    QueryCat " left outer join ig_tax t on t.tax_code=mas.tax_code"
    QueryCat "GROUP BY INV_NO,TAX_PER,mas.DIVCODE,isnull(t.itctaxstatus,'')) as b on b.divcode=a.divcode and a.inv_no=b.inv_no"
    QueryCat " where a.divcode='" & divcode & "' and month(date)='" & Format(Month(DTFROMDATE.value), "00") & "' and year(date)='" & Format(Year(DTFROMDATE.value), "0000") & "' AND DATE BETWEEN '" & Format(yfdate, "DD-MMM-YYYY") & "' AND '" & Format(yldate, "DD-MMM-YYYY") & "' "
    QueryCat "group by tax_per,isnull(b.itc,'')"
    QueryCat "order by tax_per asc", Sql

    If rs.State = 1 Then rs.Close
    rs.Open Sql, DB, adOpenKeyset, adLockReadOnly
    
    Sno = 0
    Gtax = 0: Gvalue = 0
    
    If (rs.RecordCount * 2 + cnt + 10) >= 65 Then
        Print #a, Chr(12)
        cnt = 0
     End If
    
    Print #a,
    Print #a,
    Print #a, Space(28) + Space(3) + String(79, "-")
    Print #a, Space(28) + Space(3) + Chr(27) & "E" + CENTRE("ABSTRACT", 79, " ") + Chr(27) & "F"
    STheaderABS
    gDblVat = 0: gDblCst = 0
          
     
    While Not rs.EOF
        
        Sno = Sno + 1
        
        Strvalue = ""
        
        If rs!tax_per > 0 And Trim(UCase(rs!ITC)) = "Y" Then
            Strvalue = Padl(INF(rs!TaxAmt, 2), 16, " ") + Space(18)
            gDblVat = gDblVat + rs!TaxAmt
        ElseIf rs!tax_per > 0 Then
            Strvalue = Space(18) + Padl(INF(rs!TaxAmt, 2), 16, " ") + Space(2)
            gDblCst = gDblCst + rs!TaxAmt
        Else
            Strvalue = Space(32)
        End If
        
        Print #a, Space(28) + Space(3) + Padl(Sno, 4, " ") + Space(4) + Padr(rs!Category, 6, " ") + Space(1) + Padl(Format(rs!tax_per, "#0.00"), 7, " ") + Space(2) + Padl(INF(rs!matvalue, 2), 16, " ") + Space(2) + Strvalue
        Print #a,
        cnt = cnt + 2
        Gtax = Gtax + rs!TaxAmt
        Gvalue = Gvalue + rs!matvalue
        
            If cnt >= 65 Then
                Print #a, Space(28) + Space(3) + String(79, "-")
                Print #a, Chr(12)
                pg = pg + 1
                cnt = 0
                STheaderABS
            End If
            
        rs.MoveNext
        
    Wend
    
        Print #a, Space(28) + Space(3) + String(79, "-")
        Print #a, Space(28) + Space(3) + Chr(27) & "E" + Padl("Grand Total ", 22, " ") + Space(2) + Padl(INF(Gvalue, 2), 16, " ") + Space(2) + Padl(INF(gDblVat, 2), 16, " ") + Space(2) + Padl(INF(gDblCst, 2), 16, " ") + Chr(27) & "F"
        Print #a, Space(28) + Space(3) + String(79, "-")
        cnt = cnt + 3
        Print #a, Chr(12)
    Close #a
'    a = FreeFile
'    Open "C:\SPINV.BAT" For Output As #a
'    Print #a, "CD\"
'    Print #a, "C:"
'    Print #a, "CD\"
'    Print #a, "type SPINV.TXT> PRN"
'    Close
'    RPTV.txtfile = "C:\SPINV.TXT"
'    RPTV.Batfile = "C:\SPINV.BAT"

    a = FreeFile
    Call KALBATPROCESS("SPINV")
Exit Sub
err1:
    If Err.Number = 3021 Then
        MsgBox "ERROR", vbInformation, head
        Close
        Exit Sub
    End If

End Sub
Private Sub PURheaderOLD()
On Error GoTo header_Error
    Print #a,
    Print #a, Chr(18) & Space(5) & Chr(27) & "E" & CENTRE(divname, 80, " ") & Chr(27) & "F"
    Print #a,
    Print #a, Space(5) + CENTRE("DETAILS OF YARN PURCHASE VALUE DURING THE MONTH OF " + Format(DTFROMDATE.value, "MMM-yyyy"), 74, " ") & "Pg.:" + Padr(CStr(pg), 3, " ")
    Print #a, Space(5) + String(81, "-")
    
    Print #a, Space(5) + Padr("SNO", 3, " ") + Space(1) + Padr("SUPPLIER NAME", 20, " ") + Space(1) + Padr("TINNO", 15, " ") + Space(1) + Padr("COMM.CODE", 5, " ") + Space(1) + Padl("VALUE", 12, " ") + Space(1) + Padl("TAX%", 4, " ") + Space(1) + Padl("TAX AMT", 7, " ") + Space(1) + Padr("CATEGORY", 10, " ")
    Print #a, Space(5) + String(81, "-")
Exit Sub
header_Error:
    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure header of Form Area", vbInformation, head

End Sub
Private Sub PURFOOTEROLD()
Print #a, Space(5) + String(84, "-")
End Sub
Private Sub STheader()
On Error GoTo header_Error
    Print #a,
    Print #a, Chr(18) & Space(3) & Chr(27) & "E" & CENTRE(divname, 132, " ")
    Print #a,
    Print #a, Chr(18) & Space(3); CENTRE("ANNEXURE - II : SCRAP SALES ", 132, " ")
    Print #a,
    Print #a, Space(3) + Padr("DETAILS OF SALES/TRANSFER VALUE DURING THE MONTH " + UCase(Format(DTFROMDATE.value, "MMM-yyyy")), 80, " ") & Space(10) & Padl("Dt: " & Format(Now, "dd/mm/yyyy") & Space(3) & "Pg. No.: " + CStr(pg), 42, " ") + Chr(27) & "F"
    
    Print #a, Space(3) + String(132, "-")
    Print #a, Space(3) + Chr(27) & "E" + Padl("S.No", 4, " ") + Space(1) + Padr("Name of the Buyer", 44, " ") + Space(1) + Padr("Buyer's", 12, " ") + Space(1) + Padr("Commodity", 9, " ") + Space(1) + Padl("Sales", 16, " ") + Space(1) + Padl("Rate of", 8, " ") + Space(1) + Padl("VAT/CST", 14, " ") + Space(1) + Padr("Category", 8, " ") + Space(1) + Padr("Division", 10, " ")
    Print #a, Space(3) + Padl(" ", 4, " ") + Space(1) + Padr(" ", 44, " ") + Space(1) + Padr("TIN NO", 12, " ") + Space(1) + Padr("Code", 9, " ") + Space(1) + Padl("Value (Rs.)", 16, " ") + Space(1) + Padl("Tax", 8, " ") + Space(1) + Padl("Paid (Rs.)", 14, " ") + Space(1) + Padr(" ", 8, " ") + Space(1) + Padr(" ", 10, " ") + Chr(27) & "F"
    Print #a, Space(3) + String(132, "-")
    cnt = cnt + 10
Exit Sub
header_Error:
    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure header of Form Area", vbInformation, head

End Sub
Private Sub STheaderABS()
On Error GoTo header_Error
    
    Print #a, Space(28) + Space(3) + String(79, "-")
    Print #a, Space(28) + Space(3) + Chr(27) & "E" + Padl("S.NO", 4, " ") + Space(1) + Padr("Category", 9, " ") + Space(1) + Padl("TAX %", 7, " ") + Space(2) + Padl("Sales Value", 16, " ") + Space(2) + Padl("VAT Paid", 16, " ") + Space(2) + Padl("CST Paid", 16, " ") + Chr(27) & "F"
    Print #a, Space(28) + Space(3) + String(79, "-")
    cnt = cnt + 3
Exit Sub
header_Error:
    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure header of Form Area", vbInformation, head

End Sub

Private Sub STFOOTER()
Print #a, Space(3) + String(132, "-")
End Sub

Private Sub cmdexit_Click()
Unload Me
End Sub

Private Sub cmdreport_Click()
    Sales_Rep
End Sub

Private Sub Form_Activate()
On Error GoTo Form_Activate_Error

If SalesType = "PURVAT" Then
    lblpur.Visible = True
    cmbstate.Visible = True
    Label1.Top = Label1.Top - 75
    DTFROMDATE.Top = DTFROMDATE.Top - 75
End If


Exit Sub
Form_Activate_Error:
    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Form_Activate of Form DailyStockReport", vbInformation, head
End Sub

Private Sub Form_Load()
On Error GoTo Form_Load_Error

DTFROMDATE.MinDate = yfdate
DTFROMDATE.MaxDate = yldate
DTFROMDATE.value = Format(pdate, "MMM-yyyy")


Exit Sub
Form_Load_Error:
    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Form_Load of Form DailyStockReport", vbInformation, head
End Sub
Private Sub CstSales()
       ' Dispcst
On Error GoTo CstSales_Error

        CrystalRep.Reset
        CrystalRep.Connect = connectstring
        Dispcst
        CrystalRep.ParameterFields(0) = "repmonth;" & Format(DTFROMDATE.value, "mm yyyy")
        CrystalRep.ReportFileName = App.Path & "\Report\CSTSALES.rpt"
        CrystalRep.WindowState = crptMaximized
        SendKeys ("{Enter}")
        CrystalRep.Action = 1


Exit Sub
CstSales_Error:
    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure CstSales of Form DailyStockReport", vbInformation, head
End Sub

Private Sub Dispcst()

On Error GoTo Dispcst_Error

Sql = ""

con.Execute " if exists(select name from sysobjects where xtype='v' and name='cstview') drop view cstview "

QueryCat " create view cstview as"
QueryCat " select div.*,DEPO.DEPOAMOUNT,CONSIGNEE.CONSAMOUNT,CST.CSTAMOUNT,CST.CSTAMOUNT BALANCE from "
QueryCat " (select isnull(sum(isnull(matl_value,0)),0) depoamount from ig_invhd"
QueryCat " where divcode='" & divcode & "' and month(date)='" & Format(Month(DTFROMDATE.value), "00") & "' and year(date)='" & Format(Year(DTFROMDATE.value), "0000") & "' AND DATE BETWEEN '" & Format(yfdate, "DD-MMM-YYYY") & "' AND '" & Format(yldate, "DD-MMM-YYYY") & "' and inv_type='DT' ) depo,"
QueryCat " (select isnull(sum(isnull(matl_value,0)),0) consamount from ig_invhd"
QueryCat " where divcode='" & divcode & "' and month(date)='" & Format(Month(DTFROMDATE.value), "00") & "' and year(date)='" & Format(Year(DTFROMDATE.value), "0000") & "' AND DATE BETWEEN '" & Format(yfdate, "DD-MMM-YYYY") & "' AND '" & Format(yldate, "DD-MMM-YYYY") & "' and inv_type='CS' ) consignee,"
QueryCat " (select isnull(sum(isnull(matl_value,0)),0) cstamount from ig_invhd mas"
QueryCat " left outer join ig_cexinvtype c on mas.cex_inv_type=c.cex_invtype"
QueryCat " where MAS.divcode='" & divcode & "' and month(date)='" & Format(Month(DTFROMDATE.value), "00") & "' and year(date)='" & Format(Year(DTFROMDATE.value), "0000") & "' AND DATE BETWEEN '" & Format(yfdate, "DD-MMM-YYYY") & "' AND '" & Format(yldate, "DD-MMM-YYYY") & "' and taxtype='C' ) cst, "
QueryCat " (select * from pp_divmas where divcode='" & divcode & "') div", Sql

con.Execute Sql


Exit Sub
Dispcst_Error:
    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Dispcst of Form DailyStockReport", vbInformation, head

End Sub


