Attribute VB_Name = "Inv_Preprint_sona"
Dim Cnn As Connection
Dim Rup As String
Dim X As String
Dim rup2 As String
Dim rup3 As String
Dim rate As Double
Dim cone As Double
Dim UOMRS As Recordset
Dim Y As String
Dim rs1, RS2, rs3, rs4, rs5, rs7, rs8 As Recordset
Dim memtax, rup1, rup4 As String
Dim Sno, va As Integer
Dim crdate, crdate1, descrip As String
Dim tot, tot1, tot2, tot3 As Double
Dim lph, lpc, lpd, lp, lsp, lep, blp As Integer ' len of startpackno/endpackno/bestlen(lsp,lep & blp)
Dim tmpk As String
Dim pack_no, pack_no1, pack_no2, pack_no3, pack_no4 As String
Dim pack_no5, pack_no6, pack_no7, pack_no8, pack_no9, pack_no10, pack_no11 As String
Dim Cwt, PckWt, cnt, Ct As Double
Dim RsPackWt As Recordset
Dim pagecount, sp As Integer
Dim GLOTCODE As String

Public Sub SCRAPInv_PrePrintSona(U As String, V As String)
On Error Resume Next
Dim va As Integer
Dim rs As New Recordset
Dim rs1 As Recordset
Dim RS2 As Recordset
Dim rs3 As Recordset
Dim rs4 As Recordset
Dim rs5 As Recordset
Dim rs7 As Recordset
Dim HHAD As String
Dim memtax As String
Dim rup1 As String
Dim rup2 As String
Dim rup3 As String
Dim rup4 As String
Dim X As String
Dim tot As Double
Dim Sno As Integer
Dim crdate As String
Dim crdate1 As String
Dim descrip As String
Set Cnn = New Connection
Cnn.Open connectstring
Dim tot1 As Double
Dim tot2 As Double
Dim tot3 As Double
Dim pack_no As String
Dim pack_no1 As String
Dim pack_no2 As String
Dim pack_no3 As String
Dim pack_no4 As String
Dim pack_no5 As String
Dim pack_no6 As String
Dim pack_no7 As String
Dim per As String
Dim k As Integer
Dim SPack   As String
Dim EPack   As String
Dim cnt     As Double
Dim Ct      As Double
Dim rate As Double, value As Double, total_amt As Double


per = Right(Trim(U), 2)
Set RS2 = New Recordset
             
RS2.Open "select distinct(a.invono),a.inv_type,a.pay_mode,a.cess_amt,a.edu_cessamt,a.despatch_to,a.cex_inv_no,a.invdt,a.party_code,b.slname,isnull(b.cgst,0) as cgst,b.cgstdt,b.add1," & _
    " isnull(b.add2,'') as add2,isnull(b.add3,'') as add3,isnull(c.name,'')as  city, a.cons_add1,a.cons_add2,a.cons_add3, " & _
    " a.cons_add4,isnull(a.lr_number,'') as lr_no,a.lrdate,isnull(a.prep_time,' ') ptime,isnull(a.rem_time,' ') rtime, " & _
    " a.del_date,a.vehicleno,a.inv_type,isnull(C.NAME,' ') despto,d.name,roundoff,B.rc_no,  b.slname,b.add1,b.add2, " & _
    " isnull(b.add3,'') as add3,b.city,b.pin,isnull(b.tngst,'') as tngst,isnull(b.tngstdt,'') as tngstdt, " & _
    " isnull(b.ecc,' ') as ecc,isnull(b.cgst,'')as cgst,isnull(b.cgstdt,'') as cgstdt,b.rc_no,b.phone1,b.TINNO, " & _
    " ca.name as carrier,a.Remarks,it.abbr as taxtype,a.matl_value from ig_winvhd a,fa_slmas b,ig_area c,ig_area d ,ig_carrier ca,ig_tax it where a.tax_code*=it.tax_code and a.divcode='" & divcode & "'  and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.invono between '" & Trim(Mid(V, 1, 8)) & "' " & _
    " and '" & Trim(Mid(V, 1, 8)) & "' and a.Party_code=b.slcode and b.areacode *=d.area_code and a.despatch_to *=c.area_code and a.carr_code*=ca.carrier_code order by a.invono ", Cnn, adOpenStatic
    
If RS2.EOF = True Then
    MsgBox "No Records found for selected Invoice Number", vbInformation, head
    Exit Sub
End If
    
Set rs1 = New Recordset
rs1.Open "select divname,add1,add2,isnull(add3,'') as add3,city,rc_no,pincode,phone1,fax,isnull(tngst,'') as tngst,tngstdt,isnull(cgst,'') as cgst,cgstdt,ce_code,range,range_addr1,range_addr2,range_addr3,division,isNull(division_addr1,'') as division_addr1,isNull(division_addr2,'') as division_addr2,isnull(division_addr3,'') as division_addr3 from pp_divmas where divcode='" & divcode & "'", Cnn, adOpenStatic
If rs1.EOF Then
    MsgBox "No Record Found"
    Exit Sub
End If
    
Set temprs = New Recordset
Set RPTV = New Report.ReportView
Close
Close #a
a = FreeFile
'Open "C:\PPINV.TXT" For Output As #a
 Open KALFOLDERDATA & "\PPINV.TXT" For Output As #a
SR = CStr(pdate) + Space(2)
pg1 = 1
va = 1
k = 1
cnt = 0
Ct = 0
Set rs1 = New Recordset
rs1.Open "select divname,add1,add2,isnull(add3,'') as add3,city,rc_no,pincode,phone1,fax,isnull(tngst,'') as tngst,isnull(tngstdt,'') as tngstdt,isnull(cgst,'') as cgst,isnull(cgstdt,'') as cgstdt ,ce_code,range,range_addr1,range_addr2,range_addr3,division,isNull(division_addr1,'') as division_addr1,isNull(division_addr2,'') as division_addr2,isnull(division_addr3,'') as division_addr3,collectorate,pincode from pp_divmas where divcode='" & divcode & "'", Cnn, adOpenStatic
    
Print #a,
Print #a,

Do While Not RS2.EOF
    tot1 = 0
    tot2 = 0
    tot3 = 0
    
    Set rs4 = New Recordset
    rs4.Open "select slname,add1,add2,isnull(add3,'') as add3,city,pin,isnull(tngst,'') as tngst,tngstdt , isnull(ecc,' ') as ecc,isnull(cgst,'')as cgst,cgstdt,rc_no,phone1,TINNO,TinDt from fa_slmas where slcode='" & RS2("party_code") & "'", Cnn, adOpenStatic
        
    Set rs3 = New Recordset
    'rs3.Open "select distinct a.product_code,b.description,a.cont_no,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,ISNULL(a.aed_per,0) AS aed_per,a.aed_amt,a.value,a.rate_ex,0 AS rate_units,f.description,a.tax_per,a.tax_amt,a.lsc_per,a.lsc_amt,isnull(b.bundle_wt,1) as bundle," & _
            "a.inv_type,E.DESCRIPTION AS NAME,ISNULL(A.RATE_KG,0) AS RATE_KG from ig_winvdt a,ig_product b,ig_bodt d,IG_PRODUCTTYPE E,ig_tax f where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "'  and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("invono") & "' AND E.PRODUCT_TYPE=B.PRODUCT_TYPE and f.tax_code=a.tax_code", Cnn, adOpenStatic, adLockBatchOptimistic
    'rs3.Open "select distinct a.product_code,b.description,a.cont_no,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,ISNULL(a.aed_per,0) AS aed_per,a.aed_amt,a.value,a.rate_ex,0 AS rate_units,a.tax_per,a.tax_amt,a.lsc_per,a.lsc_amt,isnull(b.bundle_wt,1) as bundle," & _
            "a.inv_type,E.DESCRIPTION AS NAME,ISNULL(A.RATE_KG,0) AS RATE_KG from ig_rinvdt a,ig_rproduct b,ig_rbodt d,ig_productTYPE E where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "'  and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & rs2("invono") & "' AND E.PRODUCT_TYPE=B.PRODUCT_TYPE", cnn, adOpenStatic, adLockBatchOptimistic
    
    rs3.Open " select distinct a.prod_code,b.scrdesc,a.qty,a.bed_per,a.bed_amt,ISNULL(a.aed_per,0) " & _
             " AS aed_per,a.aed_amt,a.Amount,a.rate,0 AS rate_units,a.st_per,a.st_amt,it_per,it_amt,edu_cessper,edu_cessamt,a.inv_type, " & _
             " a.cess_per , a.cess_amt, hs_cessper, hs_cessamt, tcs_per, educess_tcsper, educess_tcsamt, hscess_tcsamt " & _
             " from ig_winvdt a,ig_scraptype b,ig_rbodt d " & _
             " Where a.divcode = B.divcode And a.prod_code = B.scrtyp " & _
             " and a.invono='" & RS2("invono") & "'  and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "'", Cnn
  
    Dim IR As Integer
    IR = 0
    Sno = 0
        
    Set rsc = New Recordset
    rsc.Open "select name,lr_number,isnull(b.roundoff,0) as round ,isnull(totalamt,0) as total from ig_carrier a,ig_winvhd b where a.carrier_code=b.carr_code and b.invono='" & RS2("invono") & "'", Cnn
    If Not rsc.EOF Then car = rsc(0)
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
   
    Dim AgRs As Recordset
    Set AgRs = New Recordset
    AgRs.Open "Select ISNULL(Abbr,'') as Abbr from FA_SlMAs where SlCode='" & RS2(1) & "'", Cnn, adOpenStatic
    If Not AgRs.EOF Then VAgentAbbr = AgRs(0).value
   
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    
    Set AgRs = New Recordset
    AgRs.Open "Select * from ig_notify where notify_code='02'", Cnn, adOpenStatic
    If AgRs.RecordCount > 0 Then
        cenvatno = AgRs("bed_notify")
        aedno = AgRs("aed_notify")
    Else
        cenvatno = ""
        aedno = ""
    End If
    If rs3("inv_type") = "EX" Or rs3("inv_type") = "EE" Or rs3("inv_type") = "EM" Or rs3("inv_type") = "DX" Then
        Print #a, Space(30) & Chr(18) & Chr(14) + Chr(27) + "E" + "EXPORT INVOICE" + Chr(27) + "F" + Chr(18)
        Print #a, Space(4) & Chr(27) & Padr(rs4("slname"), 55, " ") & Chr(27) & "F"
    Else
        Print #a,
        Print #a, Space(4) & Chr(27) & "E" & Padr(rs4("slname"), 45, " ") & Chr(27) & "F"
    End If
    
    Print #a, Space(4) & Padr(rs4("add1"), 45, " ")
    Print #a, Space(4) & Padr(rs4("add2"), 45, " ") & Space(17) & Padr(cenvatno, 25, " ")
    Print #a, Space(4) & Padr(RS2("city") & IIf(IsNull(rs4("pin")), " ", IIf(rs4("PIN") = "", " ", "-" & rs4("pin"))), 45, " ") & Space(16) & Padr(aedno, 25, " ")
    Print #a,
    Print #a, Space(25) & Space(30) & Chr(14) & Chr(27) & "E" & Padl("BILL NO : " & Val(Mid(RS2("invono"), 3, Len(RS2("invono")))), 15, " ") & Chr(27) & "F" & Chr(18)
    Print #a,
    Print #a, Space(4) & "            " & Padr("", 25, " ") & Space(28) & Padl(Format(RS2("invdt"), "dd/mm/yy"), 10, " ")
    Print #a,
    Print #a,

    Dim DRs As Recordset
    Set DRs = New Recordset
    DRs.Open "Select ISNULL(name,'') as name from IG_area where area_code='" & RS2("despatch_to") & "'", Cnn, adOpenStatic
        
    If Not (IsNull(rs4("TINNO")) Or rs4("TINNO") = "") Then
        Print #a, Space(4) & "VAT TIN NO:" & Padr(rs4("TINNO"), 15, " ") & Space(5) & IIf(IsNull(rs4("TINDT")) = True, " ", Padr(Format(" V " & rs4("TINDT"), "DD.mm.yy"), 12, " "))
    Else
        Print #a,
    End If
    
    If Len(rs4("cgst")) > 0 Then
        Print #a, Space(4) & "CST TIN NO:" & Padr(rs4("cgst"), 16, " ") & Space(5) & IIf(IsNull(rs4("Cgstdt")), " ", Padr(Format(" C " & rs4("cgstdt"), "DD.mm.yy"), 12, " ")) & Space(26);
    Else
        Print #a, Space(37) & Space(43);
    End If
    Print #a,
    
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    descrip = rs3("scrdesc")
    Set rs5 = New Recordset
    Set rs3 = New Recordset

    'rs3.Open "select distinct a.product_code,b.description,sum(a.packs) as packs,sum(a.nett_kgs) as nett_kgs,sum(a.value) as value,sum(a.rate_ex)/count(a.rate_ex) as rate_ex,b.pack_type,sum(d.case_rate) as case_rate ,d.packchrg_wt,B.PRODUCT_TYPE,SUM(A.TAX_AMT) AS TAXAMT  from ig_winvdt a,ig_product b,ig_bodt d,IG_BOHD E where D.BO_NO=E.BO_NO AND D.BO_TYPE=E.BO_TYPE " & _
            "AND D.DIVCODE=E.DIVCODE AND A.DIVCODE=D.DIVCODE and a.invsno = d.sl_no AND a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & rs2("invono") & "' and a.inv_no=E.INV_no and a.inv_type=E.INV_type " & _
            "group by a.product_code,b.description,b.pack_type,d.packchrg_wt,B.PRODUCT_TYPE ORDER BY A.product_code", cnn, adOpenStatic
        
    rs3.Open " select distinct a.prod_code,a.prod_desc,sum(a.qty) as nett_kgs,sum(a.Amount) as value, " & _
             " sum(a.rate) as rate_ex, " & _
             " SUM(A.st_AMT) AS TAXAMT  from ig_winvdt a,ig_scraptype b where a.divcode='" & divcode & "'" & _
             " and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.divcode=b.divcode and a.prod_code=b.scrtyp and a.invono='" & RS2("invono") & "'" & _
             " group by a.prod_code,a.prod_desc ORDER BY A.prod_code ", Cnn, adOpenStatic

    Set rsb = New Recordset
    'rsb.Open "select distinct a.product_code,b.description,sum(a.packs) as packs,sum(a.nett_kgs) as nett_kgs,sum(a.value) as value,sum(a.rate_ex)/count(*) as rate_ex,b.pack_type,sum(d.case_rate) as case_rate,a.invsno from ig_winvdt a,ig_product b,ig_bodt d,IG_BOHD E where D.BO_NO=E.BO_NO AND D.BO_TYPE=E.BO_TYPE AND " & _
            " D.DIVCODE=E.DIVCODE AND A.DIVCODE=D.DIVCODE AND a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "'  and  a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & rs2("invono") & "' and a.inv_no=E.INV_no and a.inv_type=E.INV_type and a.product_code=d.product_code AND A.NETT_KGS=D.NETT_KGS  group by a.product_code,b.description,b.pack_type,d.packchrg_wt,a.invsno ORDER BY A.product_code,INVSNO", cnn, adOpenStatic
    
    rsb.Open " select distinct a.prod_code,a.prod_desc,sum(a.qty) as nett_kgs,sum(a.Amount) as value, " & _
             " sum(a.rate) as rate_ex,a.invsno from ig_winvdt a,ig_scraptype b " & _
             " where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "'  and  a.divcode=b.divcode and a.prod_code=b.scrtyp and " & _
             " a.invono='" & RS2("invono") & "' group by a.prod_code,a.prod_desc,a.invsno ORDER BY a.prod_code , INVSNO", Cnn

    Print #a, Space(4) & "POLYSTER YARN: 5509.21"
    Print #a, Space(4) & "~~~~~~~~~~~~~~~~~~~~~~"
    Do While Not rs3.EOF
        
        rate = IIf(Val(rs3!rate_ex) = 0, 0, Val(rs3!rate_ex))
        Sno = Sno + 1
        v1 = 0
'        v1 = rs3("VALUE") + rs2("CHARITY")
        value = IIf(Val(rs3("Value")) = 0, 0, Val(rs3("Value")))
         
        Print #a, Space(4) & Padr(rs3("prod_desc"), 21, " ") & Space(1) & Padl(Format("", "#0.00"), 7, " ") & Space(1) & Padl("", 7, " ") & Space(1) & Padl(Format(rs3("nett_kgs"), "#0.00"), 8, " ") & Padl(Format(rate, "#0.00"), 7, " ") & Space(1) & Padl(INF(value, 2), 14, " ")
        
        i = 48
        Set UOMRS = New Recordset
        UOMRS.Open "select Uom from ig_scraptype where scrtyp='" & rs3("prod_code") & "'and divcode='" & divcode & "'", Cnn
        UOMRS.MoveFirst
        
        UNT = UOMRS("Uom")
     ' Set rs5 = New Recordset
      '  rs5.Open "select distinct a.product_code,b.description,l.description as ldesc,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,a.aed_per,a.aed_amt,a.value,a.rate_ex,1 as rate_units,d.bo_type,d.bo_no,spack_no,epack_no,packno_code,a.invsno from ig_winvdt a,ig_product b,ig_bodt d,ig_bohd e,ig_lot l where l.lot_code = d.lot_code and e.bo_type=d.bo_type and e.bo_no=d.bo_no and e.divcode=a.divcode and" & _
                " e.inv_no=a.inv_no and e.inv_type=a.inv_type and A.divcode=b.divcode AND A.PRODUCT_CODE=B.PRODUCT_CODE AND A.divcode=D.divcode AND A.PRODUCT_CODE=D.PRODUCT_CODE AND A.CONT_TYPE=D.CONT_TYPE AND A.CONT_NO=D.CONT_NO and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & Trim(Mid(V, 1, 8)) & "' and '" & Trim(Mid(W, 1, 8)) & "'and a.divcode=b.divcode and " & _
                " a.product_code=b.product_code and a.product_code='" & rs3("product_code") & "' and a.invsno=d.sl_no" & _
                " and a.inv_no='" & rs2("invono") & "'", cnn, adOpenStatic, adLockBatchOptimistic

        pack_no = " "
             
        tot1 = tot1 + value
        rs3.MoveNext
        ci = ci + 1
        rsb.MoveNext
    Loop
        
    For i = 1 To 8 - rs3.RecordCount
      Print #a,
    Next i
      
    
    
    t1 = 0

    
   
'    Bed = IIf(IsNull(RSNOT("bed_per") Or RSNOT("bed_per") = 0), Padl("", 19, " "), Padl(RSNOT("bed_per"), 5, " ")) & Padl(INF(rs2("bed_amt"), 2), 14, " ")
    'Print #a,
    Print #a, Space(43) & Padr("SUB TOTAL", 15, " ") & Padl(INF(RS2("matl_value"), 2), 14, " ")
    Print #a,
    Print #a, Space(4) & "EXCISE DUTY EXEMPTION UNDER NOTIFICATION NO.30/2004 DT.9.7.2004"
    Print #a,
    Print #a, Space(43) & Padr("SUB TOTAL", 15, " ") & Padl(INF(RS2("matl_value"), 2), 14, " ")
    

    Set rs = New Recordset
  'Rs.Open "select distinct a.prod_code,b.scrdesc,sum(a.qty) as nett_kgs,sum(a.Amount) as value,sum(a.rate) as rate_ex, isnull(a.bed_per,0)" & _
         " as bed_per,isnull(sum(bed_amt),0) as bed_amt,isnull(aed_per,0) as aed_per,sum(isnull(aed_amt,0)) as aed_amt,isnull(a.st_per,0) as tax_per,isnull(sum(st_amt),0) as tax_amt," & _
         " isnull(sum(cess_amt),0) as cess_amt,isnull(c.edu_cessper,0) as edu_per,isnull(sum(edu_cessamt),0) as edu_amt, " & _
         " isnull(hsc_cessper,0) as hsc_per,isnull(sum(hs_cessamt),0) as hsc_amt,sum(totalamt) " & _
         " as total_amt ,isnull(sum(tcs_amt),0) as tcs_amt,isnull(sum(Educess_Tcsamt),0) as ectcs_amt, c.tcs_per,educess_tcsper,hscess_tcsper," & _
         " isnull(sum(HScess_Tcsamt),0) as hstcs_amt,c.tcs_per from ig_winvdt a,ig_scraptype b,ig_scraprate c,ig_tax d where" & _
         " a.divcode='01' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.divcode=b.divcode and a.prod_code=b.scrtyp and a.invono='" & Trim(Mid(V, 1, 8)) & "'  " & _
         " and a.prod_code=c.scrtyp group by a.prod_code,b.scrdesc,a.st_PER,a.bed_per,a.aed_per,c.hsc_cessper,c.edu_cessper,c.tcs_per,educess_tcsper,hscess_tcsper ORDER BY A.prod_code", cnn, adOpenStatic

   rs.Open "select distinct a.prod_code,b.scrdesc,sum(a.qty) as nett_kgs,sum(a.Amount) as value,sum(a.rate) as rate_ex," & _
          " isnull(a.bed_per,0) as bed_per,isnull(AA.bed_amt,0) as bed_amt,isnull(aed_per,0) as aed_per,isnull(AA.aed_amt,0) " & _
          " as aed_amt,isnull(a.st_per,0) as tax_per,isnull(AA.TAX,0) as tax_amt, isnull(AA.cess_amt,0) as cess_amt,isnull(a.cess_per,0) as Cess_per, " & _
          " isnull(c.edu_cessper,0) as edu_per,isnull(AA.edu_cessamt,0) as edu_amt,  isnull(hsc_cessper,0) as hsc_per, " & _
          " isnull(AA.hs_cessamt,0) as hsc_amt,(AA.totalamt)  as total_amt ,isnull(AA.tcs_amt,0) as tcs_amt, " & _
          " isnull(AA.Educess_Tcsamt,0) as ectcs_amt, c.tcs_per,educess_tcsper,hscess_tcsper, isnull(AA.HScess_Tcsamt,0) " & _
          " as hstcs_amt,c.tcs_per,aa.itamt,a.it_per from IG_WINVHD AA,ig_winvdt a,ig_scraptype b,ig_scraprate c,ig_tax d where " & _
          " AA.DIVCODE=A.DIVCODE AND AA.INVONO=A.INVONO AND A.INV_TYPE=AA.INV_TYPE AND " & _
          " a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.divcode=b.divcode and a.prod_code=b.scrtyp and a.invono='" & Trim(Mid(V, 1, 8)) & "' and a.prod_code=c.scrtyp " & _
          " group by a.prod_code,b.scrdesc,a.st_PER,AA.BED_AMT,AA.hs_cessamt,AA.AED_AMT,AA.CESS_AMT,AA.EDU_CESSAMT,a.bed_per, " & _
          " a.aed_per,aa.itamt,a.it_per,a.cess_per , c.hsc_cessper, c.edu_cessper,AA.TOTALAMT, c.tcs_per,AA.TAX,educess_tcsper, aa.TCS_AMT, aa.Educess_Tcsamt, aa.HScess_Tcsamt " & _
          " ,hscess_tcsper ORDER BY A.prod_code ", Cnn

    'Print #a,
    X = Num_To_Word(Round(Val(rs("total_amt")), 0))
    tot3 = tot1 + rs!bed_amt + rs!aed_amt + rs!cess_amt + rs!tax_Amt + RS2!Roundoff
    tot1 = tot1 + rs!bed_amt + rs!aed_amt + rs!cess_amt
    totd = rs!bed_amt + rs!aed_amt + rs!cess_amt
    
    If rs!cess_amt > 0 Then
        Print #a, Space(30) & Padl("CESS" & " @", 20, " ") & Space(1) & Padr(rs("cess_per") & "%", 6, " ") & Space(1) & Padl(INF(rs("cess_amt"), 2), 14, " ")
    Else
        Print #a, Space(32) & Padl("", 20, " ") & Space(6) & Padl(INF(0, 2), 14, " ")
    End If
    
    If rs!bed_amt > 0 Then
        Print #a, Space(30) & Padl("BED" & " @", 20, " ") & Space(1) & Padr(rs("bed_per") & "%", 6, " ") & Space(1) & Padl(INF(rs("bed_amt"), 2), 14, " ")
    Else
        Print #a, Space(32) & Padl("", 20, " ") & Space(6) & Padl(INF(0, 2), 14, " ")
    End If
    If rs!aed_amt > 0 Then
        Print #a, Space(30) & Padl("AED" & " @", 20, " ") & Space(1) & Padr(rs("aed_per") & "%", 6, " ") & Space(1) & Padl(INF(rs("aed_amt"), 2), 14, " ")
    Else
        Print #a, Space(32) & Padl("", 20, " ") & Space(6) & Padl(INF(0, 2), 14, " ")
    End If
    If rs("tax_amt") <> Empty And rs("tax_amt") <> "0" Then
        If IsNull(RS2("taxtype")) = True Or RS2("taxtype") = "" Then
            Set Jk = New Recordset
            Jk.Open "select B.STATE_CODE AS CUSTSTATE,D.STATE_CODE AS DIVSTATE from ig_Winvhd a, fa_slmas b,PP_DIVMAS D where A.DIVCODE=D.DIVCODE AND b.slcode=a.PARTY_code and a.INVDT Between '" & Format(yfdate, "yyyy-mm-dd") & "'  and '" & Format(yldate, "yyyy-mm-dd") & "' AND a.DIVCODE='" & divcode & "' and a.inv_type='" & U & "' AND A.INVONO='" & RS2("INVONO") & "'", Cnn, adOpenStatic
            If Jk("custstate") = Jk("divstate") Then
                Print #a, Space(30) & Padl("VAT" & " @", 20, " ") & Space(1) & Padr(rs("tax_per") & "%", 6, " ") & Space(1) & Padl(INF(rs("tax_amt"), 2), 14, " ")
            Else
                Print #a, Space(30) & Padl("CST" & " @", 20, " ") & Space(1) & Padr(rs("tax_per") & "%", 6, " ") & Space(1) & Padl(INF(rs("tax_amt"), 2), 14, " ")
            End If
        Else
            Print #a, Space(30) & Padl(RS2("taxtype") & " @", 20, " ") & Space(1) & Padr(rs("tax_per") & "%", 6, " ") & Space(1) & Padl(INF(rs("tax_amt"), 2), 14, " ")
        End If
    Else
        Print #a,
    End If
    
    If rs!ITamt > 0 Then
        Print #a, Space(30) & Padl("IT" & " @", 20, " ") & Space(1) & Padr(rs("it_per") & "%", 6, " ") & Space(1) & Padl(INF(rs("itamt"), 2), 14, " ")
    Else
        Print #a,
    End If
    If RS2("roundoff") = 0 Then
        Print #a,
    Else
        Print #a, Space(42) & Padr("ROUNDED OFF", 20, " ") & Padl(Format(RS2("roundoff"), "0.00"), 10, " ")
    End If
    'Print #a, Space(85)
    
    total_amt = IIf(Val(rs("total_amt")) = 0, 0, Val(rs("total_amt")))
    Print #a, Chr(15) & "." & Chr(18) & Chr(20)
    Print #a, Space(20) & Padr(RS2("vehicleno"), 15, " ") & Space(23) & Chr(27) + "E" & Padl(INF(total_amt, 2), 14, " ") & Chr(27) + "F"
    'Print #a, Space(85)
    aa = "": B = 0:
    Print #a,
    Print #a, Space(4) + Padr(Trim(Mid$(Num_To_Word(CStr(rs("total_amt"))), 8, Len(Num_To_Word(CStr(rs("total_amt")))))), 75, " ")
    Print #a, Chr(18)
    Print #a, Chr(12)
    RS2.MoveNext
Loop

Print #a, Chr(12)
Close #a
'a = FreeFile
'Open "C:\PPINV.BAT" For Output As #a
'Print #a, "CD\"
'Print #a, "C:"
'Print #a, "CD\"
'Print #a, "type PPINV.TXT> PRN"
'Close
'RPTV.txtfile = "C:\PPINV.TXT"
'RPTV.Batfile = "C:\PPINV.BAT"
a = FreeFile
Call KALBATPROCESS("PPINV")
er1:
    If err.Number = 3021 Then
        'MsgBox "Please enter the family details for this employee", vbInformation, head
        Close
    End If

End Sub
