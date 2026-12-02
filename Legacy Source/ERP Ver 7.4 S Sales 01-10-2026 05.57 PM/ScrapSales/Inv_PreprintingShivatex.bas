Attribute VB_Name = "Inv_PreprintShivatex"
Dim Cnn As Connection
Dim Rup As String
Dim X As String
Dim rup2 As String
Dim rup3 As String
Dim rate As Double
Dim cone As Double
Dim UOMRS As Recordset
Dim Y As String
Dim rs1 As New Recordset
Dim RS2 As New Recordset
Dim rs3 As New Recordset
Dim rs4 As New Recordset
Dim rs5 As New Recordset
Dim rs7, rs8 As Recordset
Dim pack, netwt As Double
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
Dim SqlStr As String
Dim totval As String
Dim l As Integer
Dim TotValue, totvalue1, totvalue2 As Double
Dim REP As New Report.ReportView

Public Sub Inv_PrePrint(U As String, V As String, W As String, rh As String, ln As String, c As Integer)
Dim rs As New Recordset
Dim rs1 As Recordset
Dim RS2 As Recordset
Dim rs3 As Recordset
Dim rs4 As Recordset
Dim rs5 As Recordset
On Error GoTo Inv_PrePrint_Error

Set RS2 = New Recordset
RS2.Open "select a.inv_no,a.cr_days,a.pay_mode,a.cess_amt,a.pla_bed,a.pla_aed,a.rg23a_bed,a.delivery_dt,a.despatch_to,a.bo_no,isnull(a.freight,0) as freight,isnull(a.ins_amt,0) AS INS ,a.cex_inv_no,a.date,a.cust_code,a.matl_value,isnull(a.charity,0) AS CHARITY,a.bed_amt,a.aed_amt,a.tax_amt,a.lsc_amt,a.total_amt,b.slname,isnull(b.cgst,0) as cgst,b.cgstdt,b.add1,isnull(b.add2,'') as add2,isnull(b.add3,'') as add3,isnull(c.name,'')as  city,a.cons_add1,a.cons_add2,a.cons_add3,a.cons_add4,isnull(a.lr_no,'') as lr_no,a.lr_date,isnull(a.pre_time,' ') ptime,isnull(a.rem_time,' ') rtime,a.vehicle_no,a.pla_no,a.rg23a_no,a.rg23c_no,a.rnd_off,isnull(a.cess_per,' ') cp,isnull(a.ins_per,' ') ip,a.inv_type,a.vehicle_no,isnull(C.NAME,' ') despto,e.ordrefno,e.ordredate,d.name,RND_OFF,isnull(a.brok_code,'') brcode " & _
         " from ig_invhd a,fa_slmas b,ig_area c,ig_area d ,ig_bohd e where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & Trim(Mid(V, 1, 8)) & "' and '" & Trim(Mid(W, 1, 8)) & "' and a.cust_code=b.slcode and b.areacode *=d.area_code and a.despatch_to *=c.area_code and a.inv_no*=e.inv_no and a.inv_type*=e.inv_type order by a.inv_no", Cnn, adOpenStatic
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

Exit Sub
Inv_PrePrint_Error:
    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Inv_PrePrint of Module Inv_Preprint", vbInformation, head
    Screen.MousePointer = 0

End Sub

Public Sub Inv_PrePrintFormFABNEW(U As String, V As String, W As String, rh As String, ln As String, c As Integer)
On Error Resume Next
Dim va As Integer
Dim rs As New Recordset
Dim rs1 As Recordset
Dim RS2 As Recordset
Dim rs3 As Recordset
Dim rs4 As Recordset
Dim rs5 As Recordset
Dim HHAD As String
Dim memtax As String
Dim rup1 As String
Dim rup2 As String
Dim rup3 As String
Dim rup4 As String
Dim X As String
'Dim tot1 As Double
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
  
Set RS2 = New Recordset
RS2.Open "select a.inv_no,a.cr_days,a.pay_mode,a.cess_amt,a.pla_bed,a.pla_aed,a.rg23a_bed,a.delivery_dt,a.despatch_to,a.bo_no,isnull(a.freight,0) as freight,isnull(a.ins_amt,0) AS INS ,a.cex_inv_no,a.date,a.cust_code,a.matl_value,isnull(a.charity,0) AS CHARITY,a.bed_amt,a.aed_amt,a.tax_amt,a.lsc_amt,a.total_amt,b.slname,isnull(b.cgst,0) as cgst,b.cgstdt,b.add1,isnull(b.add2,'') as add2,isnull(b.add3,'') as add3,isnull(c.name,'')as  city,a.cons_add1,a.cons_add2,a.cons_add3,a.cons_add4,isnull(a.lr_no,'') as lr_no,a.lr_date,isnull(a.pre_time,' ') ptime,isnull(a.rem_time,' ') rtime,a.vehicle_no,a.pla_no,a.rg23a_no,a.rg23c_no,a.rnd_off,isnull(a.cess_per,0) cp,isnull(a.ins_per,0) ip,a.inv_type,a.vehicle_no,isnull(C.NAME,' ') despto,e.ordrefno,e.ordredate,d.name,RND_OFF,isnull(a.brok_code,'') brcode,n.BED_NOTIFY " & _
         " from ig_invhd a,fa_slmas b,ig_area c,ig_area d ,ig_bohd e, ig_notify n where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & Trim(Mid(V, 1, 8)) & "' and '" & Trim(Mid(W, 1, 8)) & "' and a.cust_code=b.slcode and b.areacode *=d.area_code and a.despatch_to *=c.area_code and a.inv_no*=e.inv_no and a.inv_type*=e.inv_type and a.CEX_INV_TYPE *= n.NOTIFY_CODE order by a.inv_no", Cnn, adOpenStatic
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
    
Set rs1 = New Recordset
rs1.Open "select divname,add1,add2,isnull(add3,'') as add3,city,rc_no,pincode,phone1,fax,isnull(tngst,'') as tngst,isnull(tngstdt,'') as tngstdt,isnull(cgst,'') as cgst,isnull(cgstdt,'') as cgstdt ,ce_code,range,range_addr1,range_addr2,range_addr3,division,isNull(division_addr1,'') as division_addr1,isNull(division_addr2,'') as division_addr2,isnull(division_addr3,'') as division_addr3,collectorate,pincode from pp_divmas where divcode='" & divcode & "'", Cnn, adOpenStatic
    
Do While Not RS2.EOF
   tot1 = 0: tot2 = 0: tot3 = 0
        
   Set rs4 = New Recordset
   rs4.Open "select slname,add1,add2,isnull(add3,'') as add3,city,pin,isnull(tngst,'') as tngst,isnull(tngstdt,'') as tngstdt, isnull(ecc,' ') as ecc,isnull(cgst,'')as cgst,isnull(cgstdt,'') as cgstdt,rc_no from fa_slmas where slcode='" & RS2("cust_code") & "'", Cnn, adOpenStatic
        
   Set rs3 = New Recordset
   rs3.Open "select distinct a.product_code,b.description,a.cont_no,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,ISNULL(a.aed_per,0) AS aed_per,a.aed_amt,a.value,a.rate_ex,0 AS rate_units,a.tax_per,a.tax_amt,a.lsc_per,a.lsc_amt,isnull(b.bundle_wt,1) as bundle,b.pack_type from ig_invdt a,ig_product b,ig_bodt d where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and inv_no between '" & Trim(Mid(V, 1, 8)) & "' and '" & Trim(Mid(W, 1, 8)) & "' and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("inv_no") & "'", Cnn, adOpenStatic, adLockBatchOptimistic
           
   Dim IR As Integer
   IR = 0
   Sno = 0
   Set rsc = New Recordset
   rsc.Open "select name,lr_no,isnull(b.rnd_off,0) as round ,isnull(total_amt,0) as total from ig_carrier a,ig_invhd b where a.carrier_code=b.carrier_code and b.inv_no='" & RS2("inv_no") & "'", Cnn
      
   If Not rsc.EOF Then car = rsc(0)
      Print #a, Chr(18)
      Print #a,
      Print #a,
      Print #a,
      Print #a,
      Print #a, Chr(27) & "E" & Space(6) & Chr(15) & Chr(14) & Padr(rs4("slname"), 40, " ") & Chr(18)
      Print #a, Chr(27) & "E" & Space(6) & Padr(rs4("add1"), 30, " ") & Space(48) & Chr(14) & Padr(Format(Val(Right(RS2("inv_no"), 6)), "#0000"), 8, " ") & Chr(18)
      Print #a, Space(6) & Padr(rs4("add2"), 30, " ")             '***  & Space(24) & Space(14) & Chr(14) & Padr(Val(Right(rs2("inv_no"), 6)), 8, " ") & Chr(18)
      If Trim(rs4("add3")) = "" Then
         Print #a, Chr(27) & "E" & Space(6) & Padr(rs4("city") & IIf(IsNull(rs4("pin")), " ", IIf(rs4("PIN") = "", " ", "-" & rs4("pin"))), 30, " ") & Chr(27) & "F" & Space(12) & Padr(rs4("tngst"), 25, " ") & Space(11) & Padr(RS2("date"), 12, " ")
         Print #a, Space(48) & Padr(rs4("cgst"), 25, " ") & Chr(27) & "F"
      Else
         Print #a, Chr(27) & "E" & Space(6) & Padr(rs4("add3"), 30, " ") & Chr(27) & "F" & Space(12) & Padr(rs4("tngst"), 25, " ") & Space(11) & Padr(RS2("date"), 12, " ")
         Print #a, Chr(27) & "E" & Space(6) & Padr(rs4("city") & IIf(IsNull(rs4("pin")), " ", IIf(rs4("PIN") = "", " ", "-" & rs4("pin"))), 20, " ") & Chr(27) & "F";
         Print #a, Space(16) & Padr(rs4("cgst"), 25, " ")
      End If
      If Trim(rs4("add3")) = "" Then
         Print #a,
      End If
      crdate = RS2("cr_days")
      crdate1 = DateAdd("d", crdate, RS2("date"))
      Print #a,
      Print #a,
      Print #a,
      Print #a,
      Print #a,
      Print #a,
      Print #a, Space(15)
      Print #a,
      Print #a, Space(33) & Padr(RS2("BED_NOTIFY"), 30, " ")
      Print #a,
      Print #a,
      Print #a,
      Print #a,
      descrip = rs3("description")
      pack_type = rs3("Pack_type")
      Set rs3 = New Recordset
      'rs3.Open "select distinct a.product_code,b.cone_wt,b.description,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,ISNULL(a.aed_per,0) AS aed_per,a.aed_amt,a.value,a.rate_ex,a.tax_per,a.lsc_per,PACK_WT,isnull(b.bundle_wt,1) as bundle,B.PACK_TYPE,a.lsc_amt,tax_amt,d.lot_code,d.case_rate,isnull(d.cont_sno,0) as cont_sno from ig_invdt a,ig_product b,ig_bodt d where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(u, 1, 2)) & "' and inv_no between '" & v & "' and '" & w & "'and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & rs2("inv_no") & "' and a.inv_type=d.bo_type and a.product_code=d.product_code and d.pack_type='" & pack_type & "' AND A.CONT_TYPE=D.CONT_TYPE AND A.CONT_NO=D.CONT_NO and a.invsno=d.sl_no", cnn, adOpenStatic
       rs3.Open "select distinct a.product_code,b.description,a.packs,a.nett_kgs,a.value as value,a.rate_ex,d.lot_code,b.pack_type,d.case_rate,a.invsno from ig_invdt a,ig_product b,ig_bodt d,IG_BOHD E where D.BO_NO=E.BO_NO AND D.BO_TYPE=E.BO_TYPE AND D.DIVCODE=E.DIVCODE AND A.DIVCODE=D.DIVCODE AND a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and A.inv_no between '" & V & "' and '" & W & "'and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("inv_no") & "' and a.inv_no=E.INV_no and a.inv_type=E.INV_type and a.product_code=d.product_code AND A.NETT_KGS=D.NETT_KGS ORDER BY A.INVSNO", Cnn, adOpenStatic
      Do While Not rs3.EOF
         rate = Val(rs3!rate_ex) '* Val(cone1)
         Sno = Sno + 1
         Print #a, Chr(18)
         Print #a, Space(1) & Chr(15) & Padr(Sno, 3, " ") & Space(3) & Padr(rs3("description"), 48, " ") & Chr(18) & Space(5) & Padl(rs3("packs"), 4, " ") & Space(1) & Padl(INF(rs3("nett_kgs"), 3), 11, " ") & Space(4) & Padl(INF((rs3("Value") / rs3("packs")), 2), 9, " ") & Space(4) & Padl(INF(rs3("value"), 2), 12, " ") & Space(6) & Padl(INF(rs3("value"), 2), 12, " ")
         'Print #a, Space(1) & Chr(15) & Padr(sno, 3, " ") & Space(3) & Padr(rs3("description"), 48, " ") & Space(5) & Padl(rs3("packs"), 5, " ") & Space(9) & Padl(INF(rs3("nett_kgs"), 2), 8, " ") & Space(4) & Padl(INF((rs3("Value") / rs3("packs")), 2), 12, " ") & Space(13) & Padl(INF(rs3("value"), 2), 12, " ") & Chr(18) & Space(15) & Padl(INF(rs3("value"), 2), 12, " ")
         
         I = 48
         Set UOMRS = New Recordset
         UOMRS.Open "SELECT DESCRIPTION FROM IG_PACKTYPE WHERE PACK_TYPE='" & rs3!pack_type & "'", Cnn, adOpenStatic, adLockBatchOptimistic
         UOMRS.MoveFirst
            
            ' ** Modified by B.V.Srinivasan on 16-04-2005 **
         UNT = UOMRS("description")
         If rs5.State = adStateOpen Then rs5.Close
            Set rs5 = New Recordset
            rs5.Open "select distinct a.product_code,b.description,l.description as ldesc,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,a.aed_per,a.aed_amt,a.value,a.rate_ex,1 as rate_units,d.bo_type,d.bo_no,spack_no,epack_no,packno_code from ig_invdt a,ig_product b,ig_bodt d,ig_bohd e,ig_lot l where l.lot_code = d.lot_code and e.bo_type=d.bo_type and e.bo_no=d.bo_no and e.divcode=a.divcode and e.inv_no=a.inv_no and e.inv_type=a.inv_type and A.divcode=b.divcode AND A.PRODUCT_CODE=B.PRODUCT_CODE AND A.divcode=D.divcode AND A.PRODUCT_CODE=D.PRODUCT_CODE AND A.CONT_TYPE=D.CONT_TYPE AND A.CONT_NO=D.CONT_NO and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & Trim(Mid(V, 1, 8)) & "' and '" & Trim(Mid(W, 1, 8)) & "'and a.divcode=b.divcode and a.product_code=b.product_code and a.product_code='" & rs3("product_code") & "'" & _
                     " and a.inv_no='" & RS2("inv_no") & "'", Cnn, adOpenStatic, adLockBatchOptimistic
            
            pack_no = " "
            rs5.MoveFirst
        
            While Not rs5.EOF
               If pack_no = " " Then
                  If rs5("spack_no") = rs5("epack_no") Then
                     pack_no = CStr(rs5("spack_no"))
                  ElseIf rs5("spack_no") <> rs5("epack_no") Then
                     pack_no = CStr(rs5("spack_no")) & "-" & CStr(rs5("epack_no"))
                  End If
               Else
                  If CStr(rs5("spack_no")) = rs5("epack_no") Then
                     pack_no = pack_no & "," & CStr(rs5("spack_no"))
                  ElseIf rs5("spack_no") <> rs5("epack_no") Then
                     pack_no = pack_no & "," & CStr(rs5("spack_no")) & "-" & CStr(rs5("epack_no"))
                  End If
               End If
               rs5.MoveNext
            Wend
            
            pack_no1 = Mid$(pack_no, 1, 40)
            tcnt = 0
             
            If Len(pack_no1) > 0 Then
               tcnt = tcnt + 1
               Print #a, Space(4) & Chr(15) & Padr(" ", 41, " ") & Chr(18) & Space(9) & Padr(IIf(tcnt <= 1, UNT, " "), 6, " ") & Space(2) & IIf(tcnt <= 1, "KGS", " ") '& Space(2) & " Lot : " & Padr(" ", 6, " ") & Space(5) & "0.00"
               'Print #a, Space(4) & Chr(15) & Padr(" ", 41, " ") & Space(15) & Padr(IIf(TCNT <= 1, UNT, " "), 12, " ") & Space(2) & IIf(TCNT <= 1, "KGS", " ") '& Space(2) & " Lot : " & Padr(" ", 10, " ") & Space(4) & "0.00"
               
               
            End If
            tot1 = tot1 + rs3!value
            
            Set RSfabcont = New Recordset
            RSfabcont.Open "select c.cont_no,c.gauge,c.dia,c.gsm,c.fabtype from ig_fabcontdt c,ig_bodt t,ig_bohd d where" & _
                           " T.cont_type = c.cont_type And T.cont_no = c.cont_no And T.bo_no = d.bo_no And T.bo_type = d.bo_type " & _
                           " and d.inv_no='" & RS2("inv_no") & "' and d.inv_type='" & RS2("inv_type") & "' and d.divcode='" & divcode & "' and t.divcode=d.divcode and t.divcode=c.divcode and c.sno=t.cont_sno and c.sno='" & rs3("cont_sno") & "'", Cnn, adOpenStatic, adLockBatchOptimistic
            Print #a, Space(8) & "Ord. No: " & Padr(Format(Val(Right(RSfabcont("cont_no"), 6)), "#0000"), 8, " ") & Space(2) & "Dia: " & Padr(RSfabcont("dia"), 3, " ") & Space(2) & "GSM: " & Padr(RSfabcont("gsm"), 3, " ") & Space(3) & "Fab. Type: " & Padr(RSfabcont("fabtype"), 45, " ")
            rs3.MoveNext
        Loop
        
        ' *** Modified by B.V.Srinivasan on 16-04-2005
        t1 = 0
        
        If Sno > 0 Then
            t1 = 7 - Round((7 / (Sno * 3)), 0)
            For I = t1 To 7
                Print #a,
            Next I
        End If
        If Sno = 1 Then
            Print #a,
            Print #a,
            Print #a,
            Print #a,
            Print #a,
            Print #a,
            'Print #a, commented for fabric type
        End If
        If Sno = 2 Then
            Print #a,
            Print #a,
            Print #a,
            Print #a,
            'Print #a, commented for fabric type
        End If
        'I = 1
        Do While I <= 2
            Print #a,
            I = I + 1
        Loop

        Print #a, Chr(18) & Space(90) & String(12, "-")
        Print #a, Space(89) & Padl(INF(tot1, 2), 12, " ")
        Print #a,
        Print #a,
        'Print #a,
        'Print #a,
             Set rs = New Recordset
             'rs.Open "select distinct d.tax_per, d.lsc_per,B.NAME,c.vehicle_no,PRE_TIME,REM_TIME,a.PONO,a.PODATE,a.bed_amt,a.aed_amt,a.cess_amt,a.tax_Amt,a.lsc_Amt,a.rnd_off,total_Amt,c.ordrefno,c.ordredate,a.entdate from ig_invhd A,IG_CARRIER B,ig_bohd c,ig_invdt d where a.inv_no='" & rs2(0) & "' and a.date='" & Format(rs2("DATE"), "yyyy/mm/dd") & "' AND A.CARRIER_CODE=B.CARRIER_CODE AND a.INV_TYPE='" & rs2("inv_type") & "' and a.inv_no=d.inv_no and a.inv_type=c.inv_type ", cnn, adOpenStatic
             
             rs.Open "select distinct d.tax_per,d.tax_amt, d.lsc_per,c.vehicle_no AS VEHICLE,PRE_TIME,REM_TIME,a.PONO,a.PODATE," & _
                     " a.bed_amt,a.aed_amt,a.cess_amt,a.tax_Amt,a.lsc_Amt,a.rnd_off,total_Amt,c.ordrefno," & _
                     " c.ordredate,a.entdate from ig_invhd A,ig_bohd c,ig_invdt d where " & _
                     " a.inv_no='" & RS2(0) & "' and a.date='" & Format(RS2("DATE"), "yyyy/mm/dd") & "' " & _
                     " AND a.INV_TYPE='" & RS2("inv_type") & "' and a.inv_no=d.inv_no" & _
                     " and a.inv_type=d.inv_type  and a.divcode=d.divcode and a.inv_type=c.bo_type and" & _
                     " a.divcode=c.divcode ", Cnn, adOpenStatic
             
             
             X = Num_To_Word(Round(rs("total_amt"), 0))
             tot3 = tot1 + rs!bed_amt + rs!aed_amt + rs!cess_amt + rs!tax_Amt + rs!lsc_Amt + rs!rnd_off
             tot1 = tot1 + rs!bed_amt + rs!aed_amt + rs!cess_amt
             Print #a, Chr(18) & Space(89) & Padl(INF(rs("bed_amt"), 2), 12, " ")
             Print #a,
             Print #a,
             Print #a, Space(89) & Padl(INF(rs("aed_amt"), 2), 12, " ")
             Print #a,
             Print #a, ' ADDED ON 08-09-2005
             Print #a, Space(89) & Padl(INF(rs("cess_amt"), 2), 12, " ")
             Print #a, Space(41) & Padr(rs("vehicle"), 24, " ") '& Space(25) & Padl(INF(rs("cess_amt"), 2), 12, " ")
             Print #a, Space(29) & Format(rs("entdate"), "dd/mm/yyyy") & Space(1) & Padr(rs("pre_time"), 10, " ") & Space(39) & Padl(INF(tot1, 2), 12, " ")
             Print #a, Space(29) & Format(rs("entdate"), "dd/mm/yyyy") '& Space(1) & Padr(rs("rem_time"), 10, " ")
             If rs("tax_per") <> Empty And rs("tax_per") <> "0" Then
                Print #a, Space(10) & Padr(rs("ordrefno"), 15, " ") & Space(29) & Padr(rs("ordredate"), 12, " ") & Space(13) & Padl(rs("tax_per") & "%", 5, " ") & Space(5) & Padl(INF(rs("tax_amt"), 2), 12, " ")
             Else
                Print #a, Space(10) & Padr(rs("ordrefno"), 15, " ") & Space(29) & Padr(rs("ordredate"), 12, " ")
             End If
             Print #a,
             If rs("lsc_per") <> Empty And rs("lsc_per") <> "0" Then
                Print #a, Space(79) & Padl(rs("lsc_per") & "%", 5, " ") & Space(5) & Padl(INF(rs("lsc_Amt"), 2), 12, " ")
             Else
                Print #a,
             End If
             Print #a,
             Print #a, Space(89) & Padl(INF(rs("rnd_off"), 2), 12, " ")
             
             aa = "": B = 0:
             ' *** Total Invoice Value in Words and ***
             ' *** Triming more than one space      ***
             X = IIf(rs!total_amt = 0, "-- Nil --", Replace(Num_To_Word(Round(rs!total_amt, 0)), "  ", " "))
             X = Replace(X, "RUPEES ", "")
             If Len(X) > 40 Then
                 If Mid(X, 40, 1) = " " Or Mid(X, 41, 1) = " " Then
                    Print #a, Space(6) & Padr(Mid(X, 1, 40), 40, " ")
                    Print #a, Space(6) & Padr(Mid(X, 41, Len(X)), 40, " ") & Space(43) & Padl(INF(rs("total_amt"), 2), 12, " ")
                Else
                    aa = Right(Mid(X, 1, 40), 8)
                    For j = 1 To 8
                        If Mid(aa, j, 1) = " " Then
                            Exit For
                        End If
                    Next j
                    B = 40 - 8 + (j - 1)
                    Print #a, Space(6) & Padr(Mid(X, 1, B), 40, " ")
                    Print #a, Space(6) & Padr(Mid(X, B + 1, Len(X)), 40, " ") & Space(43) & Padl(INF(rs("total_amt"), 2), 12, " ")
                End If
             ElseIf Len(X) > 0 Then
                    Print #a,
                    Print #a, Space(6) & Padr(Mid(X, 1, Len(X)), 40, " ") & Space(43) & Padl(INF(rs("total_amt"), 2), 12, " ")
             End If
             
             Print #a,
             Print #a,
             Print #a,
             
             ' *** Total AED & BED amt in Words ***
             X = IIf(rs!bed_amt + rs!aed_amt = 0, "-- Nil --", Replace(Num_To_Word(Round(rs!bed_amt + rs!aed_amt, 0)), "  ", " "))
             X = Replace(X, "RUPEES ", "")
             If Len(X) > 40 Then
                 If Mid(X, 40, 1) = " " Or Mid(X, 41, 1) = " " Then
                    Print #a, Space(6) & Padr(Mid(X, 1, 40), 40, " ")
                    Print #a, Space(6) & Padr(Mid(X, 41, Len(X)), 40, " ")
                Else
                    aa = Right(X, 8)
                    For j = 1 To 8
                        If Mid(aa, j, 1) = " " Then
                            Exit For
                        End If
                    Next j
                    B = 40 - 8 + (j - 1)
                    'Print #a, Space(6) & Padr(Mid(x, 1, B), 40, " ") & Space(18) & Padl(INF(rs("total_amt"), 2), 12, " ")
                    Print #a, Space(6) & Padr(Mid(X, 1, B), 40, " ")
                    Print #a, Space(6) & Padr(Mid(X, B + 1, Len(X)), 40, " ")
                End If
             ElseIf Len(X) > 0 Then
                    'Print #a, Space(6) & Padr(Mid(x, 1, Len(x)), 40, " ") & Space(18) & Padl(INF(rs("total_amt"), 2), 12, " ")
                    Print #a, Space(6) & Padr(Mid(X, 1, Len(X)), 40, " ")
             End If
             If Len(X) = 0 Then
                    Print #a, Space(6) & "Nill"
             End If
                       
             RS2.MoveNext
             Print #a, Chr(12)
    Loop

'PRIYA
Close #a
' a = FreeFile
'    Open "C:\PPINV.BAT" For Output As #a
'    Print #a, "CD\"
'    Print #a, "C:"
'    Print #a, "CD\"
'    Print #a, "type PPINV.TXT> PRN"
'    Close
'    RPTV.txtfile = "C:\PPINV.TXT"
'    RPTV.Batfile = "C:\PPINV.BAT"
a = FreeFile
Call KALBATPROCESS("PPINV")
er1:
    If Err.Number = 3021 Then
        MsgBox "Please enter the family details for this employee", vbInformation, head
        Close
    End If
    End Sub

Public Sub Inv_PrePrintFormShivatext(invno As String, intyp As String)
Dim rs3 As New Recordset
Dim tmp As Integer
Dim dutyvalue, others As Double
Set Cnn = New Connection
Cnn.Open connectstring
Set rs1 = New Recordset
SqlStr = "select distinct a.invono as inv_no,isnull(a.matl_value,0) as matl_value, " & _
         "a.invdt,a.party_code,a.tax,a.rem_time,a.lr_number,isnull(a.roundoff,0) as rnd_off,b.invsno,b.rate,b.prod_Desc,b.qty,b.amount,a.totalamt, " & _
         "isnull(b.bed_amt,0) as bed_amt,isnull(b.edu_cessamt,0) as educess_amt ,  b.Prod_code, d.scrdesc, " & _
         "c.slname, c.add1, c.add2, c.add3, c.city, c.Pin, c.State, c.tinno, c.tindt,isnull(a.cons_add1,'') dadd1, " & _
         "isnull(a.cons_add2,'') dadd2,isnull(a.cons_add3,'') dadd3,isnull(a.cons_add4,'') dadd4,isnull(a.vehicleno, '') vehicleno , " & _
         "e.description,e.inv_cat from ig_winvhd a,ig_winvdt b,fa_slmas c,ig_scraptype d, ig_invtype e where a.party_code=c.slcode and b.divcode=d.divcode " & _
         "and b.prod_code=d.scrtyp and a.divcode=b.divcode and a.invono=b.invono  and a.inv_type=b.inv_type and a.inv_type=e.inv_type and a.divcode=e.divcode and " & _
         "a.divcode='" & divcode & "' and a.invono = '" & invno & "' and a.inv_type='" & intyp & "'  order by b.invsno"
rs1.Open SqlStr, Cnn, adOpenStatic
'SqlStr = ""
'SqlStr = SqlStr + Chr(13) & "select sum(tax_amt) as tax_amt from ig_invdt where inv_no = " & INVNO & " "
'Set RS2 = New Recordset
'RS2.Open SqlStr, Cnn, adOpenStatic
'------

'---------
If rs1.RecordCount = 0 Then
    MsgBox "No Record Found", vbInformation, head
    Exit Sub
End If

If rs3.State = 1 Then rs3.Close
    'rs3.Open "select isnull(sum(isnull(b.edu_cessamt,0)),0) as educess_amt ,isnull(sum(isnull(b.bed_amt,0)),0) as bed_amt,isnull(b.bed_per,0) bedper,isnull(b.edu_cessper,0) educessper,isnull(b.aed_per,0) as aedper,isnull(sum(isnull(b.aed_amt,0)),0) as aedamt,isnull(c.st_per,0) as st_per from ig_winvdt b,ig_winvhd a,ig_scraprate c Where c.divcode=a.divcode and b.prod_code=c.scrtyp and a.divcode = B.divcode And a.invono = B.invono And a.inv_type = B.inv_type and a.divcode='" & divcode & "' and a.invono ='" & invno & "' group by isnull(b.bed_per,0),isnull(b.edu_cessper,0), isnull(b.aed_per,0),isnull(c.st_per,0) ", Cnn, adOpenStatic
    '30-01-2018
    rs3.Open "select isnull(sum(isnull(b.edu_cessamt,0)),0) as educess_amt ,isnull(sum(isnull(b.bed_amt,0)),0) as bed_amt,isnull(b.bed_per,0) bedper,isnull(b.edu_cessper,0) educessper,isnull(b.aed_per,0) as aedper,isnull(sum(isnull(b.aed_amt,0)),0) as aedamt,0 as st_per from ig_winvdt b,ig_winvhd a,ig_scraptype c Where c.divcode=a.divcode and b.prod_code=c.scrtyp and a.divcode = B.divcode And a.invono = B.invono And a.inv_type = B.inv_type and a.divcode='" & divcode & "' and a.invono ='" & invno & "' group by isnull(b.bed_per,0),isnull(b.edu_cessper,0), isnull(b.aed_per,0),isnull(st_per,0) ", Cnn, adOpenStatic
    
    'rs3.Open " select isnull(sum(isnull(b.educess_amt,0)),0) as educess_amt , isnull(sum(isnull(b.hscess_amt,0)),0) as hscess_amt,isnull(sum(isnull(b.bed_amt,0)),0) as bed_amt,isnull(b.bed_per,0) bedper,isnull(b.educess_per,0) educessper,isnull(b.hscess_per,0) hscessper,isnull(b.tax_per,0) taxper,isnull(a.tax_amt,0) taxamt,isnull(b.aed_per,0) as aedper,isnull(sum(isnull(b.aed_amt,0)),0) as aedamt from ig_invdt b,ig_invhd a " & _
             "where a.divcode=b.divcode and a.inv_no=b.inv_no and a.inv_type=b.inv_type and a.divcode='" & divcode & "' and a.inv_no ='" & INVNO & "' and a.inv_type='" & inv_type & "' group by isnull(bed_per,0),isnull(educess_per,0),isnull(hscess_per,0),isnull(tax_per,0),isnull(aed_per,0),isnull(a.tax_amt,0) ", Cnn, adOpenKeyset, adLockReadOnly
 
pagecount = 0
sp = 0
TotValue = 0
totvalue1 = 0
totvalue2 = 0
dutyvalue = 0
pack = 0
netwt = 0
others = 0
a = FreeFile
Close
    'Open "c:\ppinvoice1.txt" For Output As #a
     Open KALFOLDERDATA & "\ppinvoice1.TXT" For Output As #a
    Print #a, Space(20) & Padr(rs1!Description, 30, " ")
    For I = 2 To 16
          Print #a,
    Next I
    'tmp = rs1("inv_no")
    'Print #a, Space(5) & Padr("", 45, " ") & Space(14) & Padl(Mid(RS2!inv_no, 3, Len(RS2!inv_no)), 10, " ")
    Print #a, Space(5) & Padr("", 45, " ") & Space(16) & Padr(IIf(Trim(rs1!inv_cat) = "E", "E - ", "") + Mid(rs1("inv_no"), 3, Len(rs1("inv_no"))), 10, " ")
    Print #a, Space(5) & Padr("M/S " & rs1!slname, 45, " ")
    Print #a, Space(5) & Padr(rs1!Add1, 45, " ") & Space(16) & Padr(Format(rs1!INVDT, "dd/mm/yy"), 10, " ")
    Print #a, Space(5) & Padr(rs1!Add2, 45, " ")
    Print #a, Space(5) & Padr(rs1!CITY, 45, " ") & Space(16) & Padr(Format(rs1!INVDT, "dd/mm/yy"), 10, " ")
    Print #a, Space(5) & Padr(rs1!Pin, 45, " ")
    Print #a, Space(5) & Padr(rs1!State, 45, " ") & Space(16) & Padr(Format(rs1!rem_time, "hh:mm AM/PM"), 14, " ")
    Print #a, Space(5) & Space(10) & Padl(rs1!TINNO, 12, " ") & Space(4) & Padl(Format(rs1!tindt, "dd/mm/yy"), 8, " ")
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    l = 0
   ' others = rs1("ins") + rs1("pchrg")
    Do While Not rs1.EOF
        'Print #a, Space(5) & Padl(rs1!INVSNO, 4, " ") & Space(2) & Padr(rs1!prod_Desc, 30, " ") & Space(1) & Padl(rs1!packs, 4, " ") & Space(1) & Padl(Format(rs1!Nett_Kgs, "0.000"), 10, " ") & Space(1) & Padl(Format(rs1!rate_kgs, "0.00"), 8, " ") & Space(5) & Padl(Round(Val(rs1!Nett_Kgs) * Val(rs1!rate_kgs)), 15, " ")
        Print #a, Space(5) & Padl(rs1!INVSNO, 4, " ") & Space(2) & Padr(rs1!Prod_desc, 30, " ") & Space(6) & Padl(rs1!qty, 10, " ") & Space(1) & Padl(Format(rs1!rate, "0.000"), 8, " ") & Space(5) & Padl(Round(rs1!Amount), 15, " ")
        l = l + 1
'        TotValue = TotValue + (Val(rs1!Nett_Kgs) * Val(rs1!rate_kgs))
        pack = pack + rs1("qty")
        netwt = netwt + rs1("rate")
        rs1.MoveNext
    Loop
    
    Print #a,
    Print #a, Space(5) & Padl(" ", 4, " ") & Space(2) & Padr("Total", 30, " ") & Space(12) & Padl(pack, 4, " ") & Padl(Format(netwt, "0.000"), 9, " ") & Space(1) & Padl(" ", 8, " ") & Space(5) & Padl(" ", 15, " ")
    For I = l To 14 '17
        Print #a,
    Next I
    rs1.MoveFirst
    'Print #a, Space(69) & Padl(INF(TotValue, 2), 17, " ")
   ' Print #a,
    Print #a, Space(69) & Padl(INF(Round(rs1("Matl_VAlue")), 2), 17, " ")
'    Print #a, Space(5) & Padr(Mid(rs1!remarks, 1, 20), 20, " ") & Space(38) & Padr(IIf(rs3!BEDPer > 0, rs3!BEDPer & "%", ""), 5, " ") & Space(3) & Padl(INF(Round(rs3!bed_amt), 2), 15, " ")
 Print #a, Space(63) & Padr(IIf(rs3!BEDPer > 0, rs3!BEDPer & "%", ""), 5, " ") & Space(3) & Padl(INF(Round(rs3!bed_amt), 2), 15, " ")
'    Print #a, Space(5) & Padr(Mid(rs1!remarks, 21), 20, " ")
Print #a,
'    Print #a, Space(5) & Padr(Mid(rs1!remarks, 42), 20, " ") & Space(38) & Padr(IIf(rs3!educessper > 0, "@" & rs3!educessper & "%", ""), 5, " ") & Space(3) & Padl(INF(Round(rs3!educess_amt), 2), 15, " ")
 Print #a, Space(63) & Padr(IIf(rs3!educessper > 0, "@" & rs3!educessper & "%", ""), 5, " ") & Space(3) & Padl(INF(Round(rs3!educess_amt), 2), 15, " ")
  ' Print #a, Space(5) & Padr(Mid(rs1!remarks, 63), 20, " ") & Space(38) & Padr(IIf(rs3!HSCESSPER > 0, "@" & rs3!HSCESSPER & "%", ""), 5, " ") & Space(3) & Padl(INF(Round(rs3!HSCESS_AMT), 2), 15, " ")
  Print #a,
  Print #a,
   'Print #a, Space(63) & Padr(IIf(rs3!HSCESSPER > 0, "@" & rs3!HSCESSPER & "%", ""), 5, " ") & Space(3) & Padl(INF(Round(rs3!HSCESS_AMT), 2), 15, " ")
    totvalue1 = TotValue + Round(rs1!matl_value, 2) + Round(Val(rs3!bed_amt) + Val(rs3!educess_amt)) '+ Val(rs3!HSCESS_AMT))
    dutyvalue = Round(Val(rs3!bed_amt) + Val(rs3!educess_amt)) ' + Val(rs3!HSCESS_AMT))
    Print #a,
    Print #a, Space(3) & Space(20) & Space(40) & Space(5) & Space(3) & Padl(INF(Round(totvalue1), 2), 15, " ")
    Print #a,
    'Print #a, Space(3) & Padr("Vehicle No : " & rs1!vehicleno, 20, " ") & Space(38) & Padr(IIf(rs3!taxPER > 0, rs3!taxPER & "%", ""), 5, " ") & Space(3) & Padl(Format(RS2!tax_Amt, "#.00"), 15, " ")
    'If rs3("taxamt") > 0 Then
   'Print #a, Space(3) & Padr(" ", 20, " ") & Space(41) & Padr(IIf(rs3!taxper > 0, rs3!taxper & "%", ""), 5, " ") & Space(2) & Padl(INF(Round(rs3!TaxAmt), 2), 15, " ")
   Print #a, Space(3) & Padr(" ", 20, " ") & Space(41) & Padr(IIf(rs3("st_per") > 0, rs3("st_per") & "%", ""), 5, " ") & Space(2) & Padl(INF(Round(rs1!Tax), 2), 15, " ")
    'Else
    'Print #a,
    'End If
    'If others > 0 Then
    'Print #a, Space(3) & Padr(" ", 20, " ") & Space(32) & Padr("Others", 9, " ") & Padl(Round(others), 5, " ")
    'Else
    'Print #a,
    'End If
   'Print #a,
    Print #a,
    Print #a, Space(69) & Padl(IIf(Format(rs1!rnd_off, "#.00") = 0, "", Format(rs1!rnd_off, "#.00")), 17, " ")
    totvalue2 = totvalue1 + Val(rs1!rnd_off) ' + Val(rs2!tax_amt)
    
    Print #a, Space(69) & Padl(INF(Round(rs1("totalamt")), 2), 17, " ")
    Print #a,
    'Print #a,
    'If Len(Num_To_Word(rs3!educess_amt)) > 6 Then
    If dutyvalue > 0 Then
    If Len(Num_To_Word(Val(dutyvalue))) >= 64 Then
        'Print #a, Space(20) & Padr(Num_To_Word(rs3!educess_amt), 49, " ") & Space(1) & Padl(rs1!lr_no, 14, "")
        'Print #a, Space(20) & Padr(Num_To_Word(rs3!educess_amt), 49, " ") & Space(1) & Padl(" ", 14, "")
         'totval = Mid(Num_To_Word(Val(totvalue1)), 7)
        Print #a, Space(20) & Chr(15) & Padr(Mid(Num_To_Word(Val(dutyvalue)), 7), 66, " ") & Chr(18)  '& Space(1) & Padl(" ", 14, "")
    Else
        'Print #a, Space(69) & Space(1) & Padl(rs1!lr_no, 14, "")
        'Print #a, Space(69) & Space(1) & Padl(" ", 14, "")
        Print #a, Space(20) & Chr(15) & Padr(Num_To_Word(Val(dutyvalue)), 66, " ") & Chr(18)
    End If
     
    Else
      Print #a,
    End If
    If Len(Num_To_Word(rs1("totalamt"))) >= 64 Then
        Print #a, Space(20) & Chr(15) & Mid(Num_To_Word(rs1("totalamt")), 1, 64) & "-" & Chr(18)
        Print #a, Space(4) & Chr(15) & Mid(Num_To_Word(rs1("totalamt")), 65, Len(Num_To_Word(rs1("totalamt")))) & Space(1) & Padr(rs1("slName"), 13, " ") & Space(1) & Padl(rs1!VehicleNo, 12, " ") & Space(1) & Padl(rs1!lr_number, 10, "") & Chr(18)
    Else
        Print #a, Space(20) & Chr(15) & Num_To_Word(rs1("totalamt")) & Chr(18)
        Print #a, Space(40) & Chr(29) & Padl(rs1!VehicleNo, 12, " ") & Space(1) & Padl(rs1!lr_number, 10, "") & Chr(18)
        End If
    
    Print #a, Chr(12)
Close #a
'Open "c:\ppinvoice1.bat" For Output As #a
'Print #a, "cd\"
'Print #a, "c:"
'Print #a, "type ppinvoice1.txt>prn"
'Close #a
'Set REP = New Report.ReportView
'REP.txtfile = "c:\ppinvoice1.txt"
'REP.Batfile = "c:\ppinvoice1.bat"
a = FreeFile
Call KALBATPROCESS("ppinvoice1")
End Sub

Public Sub Inv_PrePrintLMW(invno As String, intyp As String)
Dim rs3 As New Recordset
Dim tmp As Integer
Dim dutyvalue, others As Double
Dim Taxcode As String
Set Cnn = New Connection
Cnn.Open connectstring
Set rs1 = New Recordset
Set rs1 = Cnn.Execute("select distinct a.invono as inv_no,isnull(a.matl_value,0) as matl_value, " & _
         "a.invdt,a.party_code,a.tax,a.rem_time,a.lr_number,isnull(a.roundoff,0) as rnd_off,b.invsno,b.rate,b.prod_Desc,b.qty,b.amount,a.totalamt, " & _
         "isnull(b.bed_amt,0) as bed_amt,isnull(b.edu_cessamt,0) as educess_amt ,  b.Prod_code, d.scrdesc, " & _
         "c.slname, ISNULL(c.add1,'') AS ADD1, ISNULL(c.add2,'') AS ADD2, ISNULL(c.add3,'') AS ADD3, ISNULL(c.city,'') AS CITY, ISNULL(c.Pin,'') AS PIN, c.State, c.tinno, c.tindt,isnull(a.cons_add1,'') dadd1, " & _
         "isnull(a.cons_add2,'') dadd2,isnull(a.cons_add3,'') dadd3,isnull(a.cons_add4,'') dadd4,isnull(a.vehicleno, '') vehicleno , " & _
         "e.description,e.inv_cat,A.TCS_PER AS IT_PER,A.TCS_AMT AS IT_AMT,ISNULL(C.RC_NO,'') AS RC_NO,ISNULL(A.PREP_TIME,'') AS PREPTIME,ISNULL(C.PAY_TERMS,'') AS PAYTERMS,ISNULL(C.CGST,'') AS CST,DESPATCH_TO,A.TAX_CODE,A.MATL_VALUE,ISNULL(c.PAN,'') AS PAN,ISNULL(CIN,'') AS CIN,ISNULL(OLDSLCODE,'') AS OLDSLCODE,ISNULL(OLDSCRTYP,'') AS OLDPROD_CODE,i.[DESCRIPTION] AS tax_desc,ic.[NAME] AS carrier from ig_winvhd a,ig_winvdt b,fa_slmas c,ig_scraptype d, ig_invtype e,pp_divmas f,ig_tax i,IG_CARRIER ic where a.party_code=c.slcode and b.divcode=d.divcode " & _
         "and b.prod_code=d.scrtyp and a.divcode=b.divcode and a.invono=b.invono  and a.inv_type=b.inv_type and a.inv_type=e.inv_type and a.divcode=e.divcode AND a.tax_code=i.TAX_CODE and " & _
         "a.divcode='" & divcode & "' and a.invono = '" & invno & "' and a.inv_type='" & intyp & "' and a.divcode=f.divcode AND a.CARR_CODE=ic.CARRIER_CODE  order by b.invsno")
         
'SqlStr = ""
'SqlStr = SqlStr + Chr(13) & "select sum(tax_amt) as tax_amt from ig_invdt where inv_no = " & INVNO & " "
'Set RS2 = New Recordset
'RS2.Open SqlStr, Cnn, adOpenStatic
'------

'---------
If rs1.RecordCount = 0 Then
    MsgBox "No Record Found", vbInformation, head
    Exit Sub
End If

If rs3.State = 1 Then rs3.Close
    rs3.Open "select isnull(sum(isnull(b.edu_cessamt,0)),0) as educess_amt ,isnull(sum(isnull(b.bed_amt,0)),0) as bed_amt,isnull(b.bed_per,0) bedper,isnull(b.edu_cessper,0) educessper,isnull(b.aed_per,0) as aedper,isnull(sum(isnull(b.aed_amt,0)),0) as aedamt,isnull(c.st_per,0) as st_per from ig_winvdt b,ig_winvhd a,ig_scraprate c Where c.divcode=a.divcode and b.prod_code=c.scrtyp and a.divcode = B.divcode And a.invono = B.invono And a.inv_type = B.inv_type and a.divcode='" & divcode & "' and a.invono ='" & invno & "' group by isnull(b.bed_per,0),isnull(b.edu_cessper,0), isnull(b.aed_per,0),isnull(c.st_per,0) ", Cnn, adOpenStatic
    
    
    'rs3.Open " select isnull(sum(isnull(b.educess_amt,0)),0) as educess_amt , isnull(sum(isnull(b.hscess_amt,0)),0) as hscess_amt,isnull(sum(isnull(b.bed_amt,0)),0) as bed_amt,isnull(b.bed_per,0) bedper,isnull(b.educess_per,0) educessper,isnull(b.hscess_per,0) hscessper,isnull(b.tax_per,0) taxper,isnull(a.tax_amt,0) taxamt,isnull(b.aed_per,0) as aedper,isnull(sum(isnull(b.aed_amt,0)),0) as aedamt from ig_invdt b,ig_invhd a " & _
             "where a.divcode=b.divcode and a.inv_no=b.inv_no and a.inv_type=b.inv_type and a.divcode='" & divcode & "' and a.inv_no ='" & INVNO & "' and a.inv_type='" & inv_type & "' group by isnull(bed_per,0),isnull(educess_per,0),isnull(hscess_per,0),isnull(tax_per,0),isnull(aed_per,0),isnull(a.tax_amt,0) ", Cnn, adOpenKeyset, adLockReadOnly
 
pagecount = 0
sp = 0
TotValue = 0
totvalue1 = 0
totvalue2 = 0
dutyvalue = 0
pack = 0
netwt = 0
others = 0
a = FreeFile
Close
    'Open "c:\ppinvoice1.txt" For Output As #a
     Open KALFOLDERDATA & "\ppinvoice1.TXT" For Output As #a
    'Print #a, Space(20) & Padr(rs1!Description, 30, " ")
    
          
           'Print #a,
          'Print #a,
          'Print #a,
        'tmp = rs1("inv_no")
    'Print #a, Space(5) & Padr("", 45, " ") & Space(14) & Padl(Mid(RS2!inv_no, 3, Len(RS2!inv_no)), 10, " ")
    DES = rs1("DESPATCH_TO")
    Set RST = New Recordset
    If DES <> "" Then
        Set RST = Cnn.Execute("SELECT NAME FROM IG_AREA WHERE AREA_CODE='" & (DES) & "'")
    End If
    If RST.RecordCount <> 0 Then
        DESTO = RST(0)
    End If
    'Print #a,
     Print #a,
    Print #a, Space(59) & Padr("Pg No : 1", 11, " ") & Space(57) & Padr("Pg No : 1", 9, " ")
    
     Print #a,
     Print #a,
     Print #a,
     Print #a,
     Print #a,
          
    If rs1!slname <> "" Then
        'Print #a, Space(5) & Padr(rs1!slname, 25, " ") & Space(9) & Padr(rs1!slname, 25, " ") + Space(10) + Padr(rs1!slname, 25, " ") & Space(9) & Padr(rs1!slname, 25, " ")
        Print #a, Space(4) & Padr(rs1!slname, 35, " ") & Space(2) & Padr(rs1!slname, 30, " ") + Space(3) + Padr(rs1!slname, 34, " ") & Space(1) & Padr(rs1!slname, 26, " ")
    Else
        Print #a,
    End If

    If rs1!Add1 <> "" Then
        'Print #a, Space(5) & Padr(rs1!Add1, 33, " ") & Space(1) & Padr(rs1!Add1, 33, " ") + Space(2) + Padr(rs1!Add1, 33, " ") & Space(1) & Padr(rs1!Add1, 27, " ")
        Print #a, Space(4) & Padr(rs1!Add1, 35, " ") & Space(2) & Padr(rs1!Add1, 30, " ") + Space(3) + Padr(rs1!Add1, 34, " ") & Space(1) & Padr(rs1!Add1, 26, " ")
    Else
        Print #a,
    End If

    If rs1!Add2 <> "" Then
        'Print #a, Space(5) & Padr(rs1!Add2, 33, " ") & Space(1) & Padr(rs1!Add2, 33, " ") + Space(2) + Padr(rs1!Add2, 33, " ") & Space(1) & Padr(rs1!Add2, 25, " ")
        Print #a, Space(4) & Padr(rs1!Add2, 35, " ") & Space(2) & Padr(rs1!Add2, 30, " ") + Space(3) + Padr(rs1!Add2, 34, " ") & Space(1) & Padr(rs1!Add2, 26, " ")
    Else
        Print #a,
    End If
'
'    If rs1!Add3 <> "" Then
'        'Print #a, Space(5) & Padr(rs1!Add3, 33, " ") & Space(1) & Padr(rs1!Add3, 33, " ") + Space(2) + Padr(rs1!Add2, 33, " ") & Space(1) & Padr(rs1!Add2, 25, " ")
'    Else
'       ' Print #a,
'    End If

    If rs1!CITY <> "" Then
        If rs1!Pin <> "" Then
            st = rs1!CITY & " - " & rs1!Pin
        Else
            st = rs1!CITY
        End If
    Else
        Print #a,
    End If

    If st <> "" Then
        'Print #a, Space(5) & Padr(st, 33, " ") & Space(1) & Padr(st, 33, " ") + Space(2) + Padr(st, 33, " ") & Space(1) & Padr(st, 25, " ")
        Print #a, Space(5 - 1) & Padr(st, 35, " ") & Space(2) & Padr(st, 30, " ") + Space(3) + Padr(st, 34, " ") & Space(1) & Padr(st, 26, " ")
    Else
        Print #a,
    End If
      
'    Print #a,
    'Print #a,
    
    
'    Print #a, Space(21) & Padl("PAN", 15, " ") & Padr(" : ", 3, " ") & Padr(rs1("pan"), 15, " ") + Space(35) + Padl("PAN", 15, " ") & Padr(" : ", 3, " ") & Padr(rs1("pan"), 15, " ")
    
    If rs1("CIN") <> "" Then
        Print #a, Space(21 - 10) & Chr(27) + "E" + Padl("CIN", 21, " ") & Padr(" : ", 3, " ") & Padr(rs1("CIN"), 21, " ") + Chr(27) + "F" + Space(35 - 5) + Chr(27) + "E" + Padl("CIN", 15, " ") & Padr(" : ", 3, " ") & Padr(rs1("CIN"), 21, " ") + Chr(27) + "F"
    Else
        Print #a,
    End If

    
    If rs1("inv_no") <> "" Then
        'Print #a, Space(12) & Padl(rs1("inv_no"), 10, " ") & Space(31) & Padr(rs1!PARTY_CODE, 10, " ") + Space(20) + Padl(rs1("inv_no"), 10, " ") & Space(28) & Padr(rs1!PARTY_CODE, 10, " ")
        invno = "199" & Left(rs1("inv_no"), 2) & Right(rs1("inv_no"), 5)
        Print #a, Space(15 - 2) + Padr(invno, 20, "") + Space(6 + 20 - 4) + Padr(rs1("oldslcode"), 20, "") + Space(3 + 4) + Padr(invno, 20, "") + Space(6 + 20 - 4) + Padr(rs1("oldslcode"), 20, "")
    Else
        Print #a,
    End If
    
    If rs1("CST") <> "" Then
        ''Print #a, Space(49) & Padl(rs1("CST"), 10, " ") + Space(58) + Padl(rs1("CST"), 10, " ")
        Print #a, Space(49 + 6 - 4) & Padl(rs1("CST"), 11, " ") + Space(58) + Padl(rs1("CST"), 11, " ")
    Else
        Print #a,
    End If
    
'    If rs1!INVDT = "" And rs1!TINNO = "" Then
'        Print #a,
'    Else
'        If rs1!TINNO <> "" Then
'            'Print #a, Space(14) & Padl(Format(rs1!invdt, "DD-MM-YYYY"), 10, " ") & Space(29) & Padr("TIN:", 4, " ") & Padr(rs1!TINNO, 10, " ") + Space(18) + Padl(Format(rs1!invdt, "DD-MM-YYYY"), 10, " ") & Space(26) & Padr("TIN:", 4, " ") & Padr(rs1!TINNO, 10, " ")
'             Print #a, Space(15 - 2) + Padr(Format(rs1("INVDT"), "dd-mmm-yyyy"), 11, " ") + Space(26 + 3 + 2) + Padr(rs1!TINNO, 20, "") + Space(14 - 3 - 4) + Padr(Format(rs1("INVDT"), "dd-mmm-yyyy"), 11, " ") + Space(26 + 3 + 4 - 2) + Padr(rs1("TINNO"), 20, "")
'        Else
'            'Print #a, Space(14) & Padl(Format(rs1!invdt, "DD-MM-YYYY"), 10, " ") & Space(31) & Padr(" ", 4, " ") & Padr(" ", 10, " ") + Space(18) + Padl(Format(rs1!invdt, "DD-MM-YYYY"), 10, " ") & Space(31) & Padr(" ", 4, " ") & Padr(" ", 10, " ")
'            Print #a, Space(15 - 2) + Padr(Format(rs1("INVDT"), "dd-mmm-yyyy"), 11, " ") + Space(60 - 2) + Padr(Format(rs1("INVDT"), "dd-mmm-yyyy"), 11, " ")
'        End If
'    End If
'
    
        If rs1!TINNO <> "" Then
             Print #a, Space(15 - 2) + Padr(Format(rs1("INVDT"), "dd-mmm-yyyy"), 11, " ") + Space(26 + 3 + 2) + Padr(rs1!TINNO, 20, "") + Space(14 - 3 - 4) + Padr(Format(rs1("INVDT"), "dd-mmm-yyyy"), 11, " ") + Space(26 + 3 + 4 - 2) + Padr(rs1("TINNO"), 20, "")
        Else
            Print #a, Space(15 - 2) + Padr(Format(rs1("INVDT"), "dd-mmm-yyyy"), 11, " ") + Space(60 - 2) + Padr(Format(rs1("INVDT"), "dd-mmm-yyyy"), 11, " ")
        End If
    
        
    Print #a,
    Print #a,
    'Print #a,
    'Print #a,
    
    If rs1!PAYTERMS <> "" Then
        'Print #a, Space(14) & Padr((rs1!PAYTERMS), 20, " ") + Space(51) + Padr((rs1!PAYTERMS), 20, " ")
        Print #a, Space(14) & Padr((rs1!PAYTERMS), 30, " ") + Space(41) + Padr((rs1!PAYTERMS), 30, " ")
    Else
        Print #a,
    End If
    
    'Print #a,
    'Print #a,
    
    If rs1("carrier") <> "" Then
        Print #a, Space(14) & Padr((rs1("carrier")), 30, " ") + Space(41) + Padr((rs1("carrier")), 30, " ")
    Else
        Print #a,
    End If


    If rs1("lr_number") <> "" Then
        Print #a, Space(14) & Padr((rs1("lr_number")), 8, " ") + Space(26) + Space(20) + Space(17) + Padr((rs1("lr_number")), 8, " ") + Space(23) + Space(20)
    Else
         Print #a,
    End If


    
    ''Print #a,
    
    If rs1!PREPTIME <> "" Then
        'Print #a, Space(49) & Padl(Format(rs1!invdt, "DD/MM/YYYY"), 10, " ") & Space(1) & Padr(Format(rs1!PREPTIME, "hh:mm AM/PM"), 10, " ") + Space(47) + Padl(Format(rs1!invdt, "DD/MM/YYYY"), 10, " ") & Space(1) & Padr(Format(rs1!PREPTIME, "hh:mm AM/PM"), 8, " ")
        Print #a, Space(13); Padl(" ", 14, " ") & Space(25 - 2) & Padl(Format(rs1!INVDT, "DD-MMM-YYYY"), 8 + 4, " ") & Space(1) & Padr(Format(rs1!PREPTIME, "hh:mm"), 8 - 3, " ") + Space(13 + 2) + Padl(" ", 14, " ") & Space(25 - 4) & Padl(Format(rs1!INVDT, "DD-MMM-YYYY"), 8 + 4, " ") & Space(1) & Padr(Format(rs1!PREPTIME, "hh:mm"), 8 - 3, " ")
    Else
        Print #a,
    End If
    
    If rs1!VehicleNo <> "" Then
        'Print #a, Space(14); Padl(rs1!VehicleNo, 10, " ") & Space(25) & Padl(Format(rs1!INVDT, "DD/MM/YYYY"), 10, " ") & Space(1) & Padr(Format(rs1!rem_time, "hh:mm AM/PM"), 8, " ") + Space(15) + Padl(rs1!VehicleNo, 10, " ") & Space(24) & Padl(Format(rs1!INVDT, "DD/MM/YYYY"), 10, " ") & Space(1) & Padr(Format(rs1!rem_time, "hh:mm AM/PM"), 8, " ")
        Print #a, Space(13 - 5); Padl(rs1!VehicleNo, 14, " ") & Space(25 - 2 + 5) & Padl(Format(rs1!INVDT, "DD-MMM-YYYY"), 8 + 4, " ") & Space(1) & Padr(Format(rs1!rem_time, "hh:mm"), 8 - 3, " ") + Space(15 + 2 - 5) + Padl(rs1!VehicleNo, 14, " ") & Space(23 - 4 + 5) & Padl(Format(rs1!INVDT, "DD-MMM-YYYY"), 8 + 4, " ") & Space(1) & Padr(Format(rs1!rem_time, "hh:mm"), 8 - 3, " ")
    Else
        'Print #a, Space(14); Padl(" ", 10, " ") & Space(25) & Padl(Format(rs1!INVDT, "DD/MM/YYYY"), 10, " ") & Space(1) & Padr(Format(rs1!rem_time, "hh:mm AM/PM"), 8, " ") + Space(4) + Padl(" ", 10, " ") & Space(24) & Padl(Format(rs1!INVDT, "DD/MM/YYYY"), 10, " ") & Space(1) & Padr(Format(rs1!rem_time, "hh:mm AM/PM"), 8, " ")
         Print #a, Space(13); Padl(" ", 14, " ") & Space(25 - 2) & Padl(Format(rs1!INVDT, "DD-MMM-YYYY"), 8 + 4, " ") & Space(1) & Padr(Format(rs1!rem_time, "hh:mm"), 8 - 3, " ") + Space(15) + Padl(" ", 14, " ") & Space(23 - 1) & Padl(Format(rs1!INVDT, "DD-MMM-YYYY"), 8 + 4, " ") & Space(1) & Padr(Format(rs1!rem_time, "hh:mm"), 8 - 3, " ")
    End If
    
    
    Print #a,
    
'    Print #a, Space(7) & Padr("Draw No/Desc", 25, " ") & Space(2) & Padl("CHAP", 4, " ") & Space(1) & Padl("EX", 2, " ") & Space(1) & Padl("QTY", 4, " ") & Space(2) & Padl("UOM", 3, " ") & Space(2) & Padl("RATE", 8, " ") & Space(3) & Padr("VALUE", 15, " ");
'    Print #a, Space(7) & Padr("Draw No/Desc", 25, " ") & Space(2) & Padl("CHAP", 4, " ") & Space(1) & Padl("EX", 2, " ") & Space(1) & Padl("QTY", 4, " ") & Space(2) & Padl("UOM", 3, " ") & Space(2) & Padl("RATE", 8, " ") & Space(3) & Padr("VALUE", 15, " ")
    
    'Print #a, Space(5) + Padl("DRAW.NO./DESC.", 14, "") + Padl("CHAP.", 6, "") + Padl("EX.RATE", 8, "") + Padl("QTY", 8, "") + Padl("UOM", 5, "") + Padl("RATE", 8, "") + Padl("VALUE", 10, "") + Space(12) + Padl("DRAW.NO./DESC.", 12, "") + Padl("CHAP.", 8, "") + Padl("EX.RATE", 8, "") + Padl("QTY", 8, "") + Padl("UOM", 5, "") + Padl("RATE", 8, "") + Padl("VALUE", 10, "")
     
     Print #a, Space(5 + 1) + Padl("DRAW.NO/DESC", 12, "") + Padl("           ", 14, "") + Padl("QTY", 8, "") + Padl("UOM", 5, "") + Space(1) + Padl("RATE", 8 - 1, "") + Padl("VALUE", 10 + 1, "") + Space(9 - 2 + 2) + Padl("DRAW.NO/DESC", 12, "") + Padl("           ", 14, "") + Space(1) + Padl("QTY", 8, "") + Space(1) + Padl("UOM", 5, "") + Space(1 - 1) + Padl("RATE", 8, "") + Padl("VALUE", 10, "")
     
    Print #a,
    l = 0
   ' others = rs1("ins") + rs1("pchrg")
   isno = 0
    Do While Not rs1.EOF
        isno = isno + 1
        'Print #a, Space(5) & Padl(rs1!INVSNO, 4, " ") & Space(2) & Padr(rs1!prod_Desc, 30, " ") & Space(1) & Padl(rs1!packs, 4, " ") & Space(1) & Padl(Format(rs1!Nett_Kgs, "0.000"), 10, " ") & Space(1) & Padl(Format(rs1!rate_kgs, "0.00"), 8, " ") & Space(5) & Padl(Round(Val(rs1!Nett_Kgs) * Val(rs1!rate_kgs)), 15, " ")
        ITPER = rs1("IT_PER")
        ITamt = rs1("IT_AMT")
        RCNO = rs1("RC_NO")
        Taxcode = rs1("TAX_CODE")
        TaxAmt = rs1("TAX")
        GRoss = rs1("MATL_VALUE")
        grand = rs1("totalamt")
        If rs1!Prod_CODE <> "" Then
            PCODE = rs1!Prod_CODE
        End If
        Set RST1 = New Recordset
        Set RST1 = Cnn.Execute("SELECT UOM FROM IG_SCRAPTYPE WHERE SCRTYP='" & (PCODE) & "'")
        If RST1.RecordCount <> 0 Then
            UOM = RST1(0)
        End If
        
        If Taxcode <> "" Then
            Set RST1 = Cnn.Execute("SELECT ST_PER,ABBR FROM IG_TAX  WHERE TAX_CODE='" & (Taxcode) & "'")
            If RST1.RecordCount <> 0 Then
                TAXPER = RST1(0)
                ABBR = RST1(1)
            End If
        Else
            TAXPER = ""
            TaxAmt = ""
        End If
        
        ''Print #z, Space(7) + Padl(isno, 2, " ") + Space(1) + Padr(RSnew("Product_code"), 10, " ") + Padl("0.00", 4, " ") + Padl(INF(RSnew("RATE_EX"), 2), 7, " ") + Padl(INF(RSnew("NETT_KGS"), 3), 10, " ") + Padl(RSnew("UOM"), 7, " ") + Padl(INF(RSnew("Rate_Nett"), 2), 7, " ") + Padl(INF(RSnew("Value"), 2), 12, " ") + Space(4) + Padl(isno, 2, " ") + Space(1) + Padr(RSnew("Product_code"), 10, " ") + Padl("0.00", 4, " ") + Padl(INF(RSnew("RATE_EX"), 2), 8, " ") + Padl(INF(RSnew("NETT_KGS"), 3), 10, " ") + Padl(RSnew("UOM"), 7, " ") + Padl(INF(RSnew("Rate_Nett"), 2), 8, " ") + Padl(INF(RSnew("Value"), 2), 12, " ")
        
        'Print #a, Space(5) + Padl(ISNO, 2, " ") + Space(1) + Padr(rs1!Prod_CODE, 12, " ") + Padl("0.00", 4, " ") + Padl("0", 7, " ") + Padl(Format(rs1!qty, "0.000"), 10, " ") + Padl(UOM, 5, " ") + Padl(Format(rs1!rate, "0.000"), 9, " ") + Padl(Format(Round(rs1!amount), "0.00"), 9, " ") + Space(12) + Padl(ISNO, 2, " ") + Space(1) + Padr(rs1!Prod_CODE, 12, " ") + Padl("0.00", 4, " ") + Padl("0", 7, " ") + Padl(Format(rs1!qty, "0.000"), 10, " ") + Padl(UOM, 5, " ") + Padl(Format(rs1!rate, "0.000"), 9, " ") + Padl(Format(Round(rs1!amount), "0.00"), 9, " ")
        
        'Print #a, Space(5) + Padl(ISNO, 2, " ") + Space(1) + Padr(rs1!Prod_CODE, 12, " ") + Padl("0.00", 4, " ") + Padl("0", 7, " ") + Padl(Format(rs1!qty, "0.000"), 10, " ") + Padl(UOM, 5, " ") + Padl(Format(rs1!rate, "0.000"), 9, " ") + Padl(Format(Round(rs1!amount), "0.00"), 9, " ") + Space(12) + Padl(ISNO, 2, " ") + Space(1) + Padr(rs1!Prod_CODE, 12, " ") + Padl("0.00", 4, " ") + Padl("0", 7, " ") + Padl(Format(rs1!qty, "0.000"), 10, " ") + Padl(UOM, 5, " ") + Padl(Format(rs1!rate, "0.000"), 9, " ") + Padl(Format(Round(rs1!amount), "0.00"), 9, " ")
        
        'Print #a, Space(4) + Padl(isno, 2, " ") + Space(1) + Padr(rs1("OLDProd_code"), 13, " ") + Padl("    ", 4, " ") + Space(1) + Padl("    ", 6, " ") + Padl(INF(rs1("QTY"), 3), 9, " ") + Space(1) + Padl(UOM, 5, " ") + Padl(INF(rs1("RATE"), 2), 7, "    ") + Space(1) + Padl(INF(rs1("AMOUNT"), 2), 12, " ") + Space(4 + 2 - 1) + Padl(isno, 2, " ") + Space(1) + Padr(rs1("OLDProd_code"), 12, " ") + Space(3) + Padl("    ", 4, " ") + Padl("    ", 7, " ") + Padl(INF(rs1("QTY"), 3), 9, " ") + Space(1) + Padl(UOM, 5, " ") + Padl(INF(rs1("RATE"), 2), 7, " ") + Space(1) + Padl(INF(rs1("AMOUNT"), 2), 12, " ")
        
        Print #a, Space(4) + Padl(isno, 2, " ") + Space(1) + Padr(rs1("OLDProd_code"), 13, " ") + Padl("    ", 4, " ") + Space(1) + Padl("    ", 6, " ") + Padl(INF(rs1("QTY"), 3), 9, " ") + Space(1) + Padl(UOM, 5, " ") + Padl(Format(rs1("RATE"), "0.00"), 7, "    ") + Space(1) + Padl(INF(rs1("AMOUNT"), 2), 12, " ") + Space(4 + 2 - 1) + Padl(isno, 2, " ") + Space(1) + Padr(rs1("OLDProd_code"), 12, " ") + Space(3) + Padl("    ", 4, " ") + Padl("    ", 7, " ") + Padl(INF(rs1("QTY"), 3), 9, " ") + Space(1) + Padl(UOM, 5, " ") + Padl(Format(rs1("RATE"), "0.00"), 7, " ") + Space(1) + Padl(INF(rs1("AMOUNT"), 2), 12, " ")
                                                                                                                                                                                                                                            'Padl(Format(grand, "0.00"), 8, " ")
        
        '''Print #a, Space(6) & Padr(rs1!Prod_CODE, 25, " ") & Space(2) & Padl("0.00", 4, " ") & Space(1) & Padl("0", 2, " ") & Space(1) & Padl(rs1!qty, 4, " ") & Space(2) & Padl(UOM, 3, " ") & Space(3) & Padl(Format(rs1!rate, "0.000"), 8, " ") & Space(3) & Padr(Round(rs1!amount), 15, " ")
        co = co + 1
        Print #a, Space(8) & Padr(rs1!Prod_desc, 50, " ") + Space(21 - 4) + Padr(rs1!Prod_desc, 50, " ")
        co = co + 1
        Print #a,
        co = co + 1
'        l = l + 1
''        TotValue = TotValue + (Val(rs1!Nett_Kgs) * Val(rs1!rate_kgs))
'        pack = pack + rs1("qty")
'        netwt = netwt + rs1("rate")
        rs1.MoveNext
    Loop
    
    ACT = 22 - co
    For I = 1 To ACT
        Print #a,
    Next I
    NO = Num_To_Word(Val(ITamt))
    
    If Len(NO) > 40 Then
            NO1 = Mid(NO, 1, InStrRev(Left(NO, 40), " ") - 1)
            NO2 = Mid(NO1, InStrRev(Left(NO, 40), " "))
        Else
            NO1 = NO
            NO2 = ""
        End If
        
    'Print #a, 'Space(7) & Padl("SER.TAX R.C. NO : ", 17, " ") & Space(1) & Padr(RCNO, 10, " ") + Space(46) + Padl("SER.TAX R.C. NO : ", 17, " ") & Space(1) & Padr(RCNO, 10, " ")
    'Print #a, 'Space(7) & Padl("IT", 2, " ") & Space(1) + Padl(ITPER, 2, " ") & Padl("%", 1, " ") & Space(1) & Padl(": ", 1, " ") & Space(1) & Padl("Rs.", 3, " ") & Padr(Trim(Mid(NO1, 9, Len(NO1))), 45, " ") + Space(17) + Padl("IT", 2, " ") & Space(1) & Padl(ITPER, 2, " ") & Padl("%", 1, " ") & Space(1) & Padl(": ", 2, " ") & Space(1) & Padl("Rs.", 3, " ") & Padr(Trim(Mid(NO1, 9, Len(NO1))), 40, " ")
    'Print #a, 'Space(16) & Padl(NO2, 30, " ")
    Print #a, Space(5) + "Amount in Words :" & Space(55 - 3 + 1) & "Amount in Words :" 'Space(16) & Padr("(Payable)", 10, " ") + Space(65) + Padr("(Payable)", 10, " ")
    
    
    samtinwordtot = ""
    'samtinwordtot = Num_To_Word(CDbl(rs1("totalamt"))) 'rs1("totalamt")
    samtinwordtot = Num_To_Word(CDbl(grand))
    If Len(samtinwordtot) > 55 Then
        Print #a, Space(5) & Padr(Mid(samtinwordtot, 1, InStrRev(samtinwordtot, " ", 55)), 45 + 10, " ") & Space(25 - 10) & Padr(Mid(samtinwordtot, 1, InStrRev(samtinwordtot, " ", 55)), 45 + 10, " ") 'Space(7) & Padl("CESS", 4, " ") & Space(3) & Padl(":", 1, " ") & Padl("Rs. ", 4, " ") & Padl("Only (Payable)", 15, " ") + Space(47) + Padl("CESS", 4, " ") & Space(4) & Padl(":", 1, " ") & Padl("Rs. ", 4, " ") & Padl("Only (Payable)", 15, " ")
        Print #a, Space(5) & Padr(Mid(samtinwordtot, InStrRev(samtinwordtot, " ", 55), 45), 45, " ") & Space(25) & Padr(Mid(samtinwordtot, InStrRev(samtinwordtot, " ", 55), 45), 45, " ") 'Space(3) & Padl("Despatch To", 15, " ") & Space(5) & Padl(":", 1, " ") & Space(1) & Padl(DESTO, Len(DESTO), " ") + Space(45) + Padl("Despatch To", 15, " ") & Space(5) & Padl(":", 1, " ") & Space(1) & Padl(DESTO, Len(DESTO), " ")
    Else
        Print #a, Space(5) & Padr(Mid(samtinwordtot, 1, InStrRev(samtinwordtot, " ", 55)), 45 + 10, " ") & Space(25 - 10) & Padr(Mid(samtinwordtot, 1, InStrRev(samtinwordtot, " ", 55)), 45 + 10, " ")
        Print #a,
    End If
   
    
    
    If Taxcode = "WT" Then
        Print #a, 'Space(3) & Padl(ABBR, 6, " ") & Space(1) & Padr(" ", 3, " ") & Padr(" ", 1, " ") + Space(63) + Padl(ABBR, 6, " ") & Space(1) & Padr(" ", 3, " ") & Padr(" ", 1, " ")
    Else
        Print #a, 'Space(4) & Padl(ABBR, 6, " ") & Space(1) & Padr(TAXPER, 3, " ") & Padr("%", 1, " ") + Space(63) + Padl(ABBR, 6, " ") & Space(1) & Padr(TAXPER, 3, " ") & Padr("%", 1, " ")
    End If
    'Print #a, Space(5) & Padl(" ", 4, " ") & Space(2) & Padr("Total", 30, " ") & Space(12) & Padl(pack, 4, " ") & Padl(Format(netwt, "0.000"), 9, " ") & Space(1) & Padl(" ", 8, " ") & Space(5) & Padl(" ", 15, " ")
    
    rs1.MoveFirst
  'Print #a,
  'Print #a,
    'Print #a,
    Print #a,
    Print #a,
    Print #a,
    'Print #a,
    
    'Print #a, Space(9) & Padl("GROSS", 5, " ") & Space(5) & Padl("B.E.D/ST/CESS", 13, " ") & Space(5) & Padl("VAT", 3, " ") & Space(0) & Padl(TAXPER, 2, " ") & Space(0) & Padl("%", 2, " ") & Space(17) & Padl("IT", 2, " ") & Space(1) & Padl(rs1("IT_PER"), 2, " ") & Padl("%", 2, " ") + Space(12) + Padl("GROSS", 5, " ") & Space(5) & Padl("B.E.D/ST/CESS", 13, " ") & Space(5) & Padl("VAT", 3, " ") & Space(0) & Padl(TAXPER, 2, " ") & Space(0) & Padl("%", 2, " ") & Space(13) & Padl("IT", 2, " ") & Space(1) & Padl(rs1("IT_PER"), 2, " ") & Padl("%", 2, " ")
    'Print #a,
    'Print #a, Space(9) & Padr(Format(GRoss, "0.00"), 10, " ") & Space(1) & Padl(" ", 12, " ") & Space(1) & Padl(TaxAmt, 8, " ") & Space(18) & Padl(ITamt, 8, " ") + Space(13) + Padr(Format(GRoss, "0.00"), 10, " ") & Space(1) & Padl(" ", 12, " ") & Space(1) & Padl(TaxAmt, 8, " ") & Space(13) & Padl(ITamt, 8, " ")
      
      Print #a,
      'Print #a,
      
      Print #a, Space(2) + Padl(("GROSS"), 10, "");
               
        Print #a, Padl(rs1("Tax_desc"), 15, " ");
                
        If Val(rs1("IT_PER")) > 0 Then
             SIT = "IT" & "@" & rs1("IT_PER") & "%"
          Print #a, Padl(SIT, 11, " ");
        Else
          Print #a, Padl(" ", 11, " ");
        End If
    
        Print #a, Padl(" ", 15 - 3, " ");
        Print #a, Padl(" ", 11, " ");
        Print #a, Space(9);
    
        Print #a, Space(2) + Padl(("GROSS"), 10, "");
        Print #a, Padl(rs1("Tax_desc"), 15, " ");
                
        If Val(rs1("IT_PER")) > 0 Then
             SIT = "IT" & " " & rs1("IT_PER") & "%"
          Print #a, Padl(SIT, 11, " ");
        Else
          Print #a, Padl(" ", 11, " ");
        End If
    
        Print #a, Padl(" ", 15 - 3, " ");
        Print #a, Padl(" ", 11, " ")
    
    Print #a,
    
    Print #a, Padl(INF(GRoss, 2), 15, " ") + Padl(INF(Val(TaxAmt & ""), 2), 12, " ") + Padl(INF(ITamt, 2), 10, " ") + Padl("", 14, " ") + Padl("", 12, " ") + Space(8) + Padl(INF(GRoss, 2), 14, " ") + Padl(INF(TaxAmt, 2), 14 - 3, " ") + Padl(INF(ITamt, 2), 10 + 3, " ") + Padl("", 14, " ") + Padl("", 12, " ")
        
    
    
    For I = 1 To 5 - 1
        Print #a,
    Next I
    
    grand = rs1("totalamt")
    'Print #a,
    'Print #a,
    Print #a, Space(58) & Padl(Format(grand, "0.00"), 8, " ") + Space(56) + Padl(Format(grand, "0.00"), 8, " ")
    Print #a, Chr(12)
Close #a
'Open "c:\ppinvoice1.bat" For Output As #a
'Print #a, "cd\"
'Print #a, "c:"
'Print #a, "type ppinvoice1.txt>prn"
'Close #a
'Set REP = New Report.ReportView
'REP.txtfile = "c:\ppinvoice1.txt"
'REP.Batfile = "c:\ppinvoice1.bat"
a = FreeFile
Call KALBATPROCESS("ppinvoice1")
End Sub

Public Sub Inv_PrePrintForm(U As String, V As String, W As String, rh As String, ln As String)
On Error Resume Next
Set Cnn = New Connection
Cnn.Open connectstring
pagecount = 0
    Set Cnn = New Connection
    Cnn.Open connectstring
    Set RS2 = New Recordset
    RS2.Open "select a.inv_no,a.cess_amt,isnull(a.freight,0) as freight,a.ins_amt AS INS ,a.cex_inv_no,a.date,a.cust_code,a.matl_value,a.charity AS CHARITY,a.bed_amt,a.aed_amt,a.tax_amt,a.lsc_amt,a.total_amt,b.slname,isnull(b.cgst,0) as cgst,b.cgstdt,b.add1,isnull(b.add2,'') as add2,isnull(b.add3,'') as add3,c.name as city,a.cons_add1,a.cons_add2,a.cons_add3,a.cons_add4,isnull(a.lr_no,0) as lr_no,a.lr_date,a.pre_time,a.rem_time,a.vehicle_no,a.pla_no,a.rg23a_no,a.rg23c_no,a.rnd_off,a.cess_per,a.inv_type,a.date,a.vehicle_no,a.pre_time,a.rem_time,e.ordrefno,e.ordredate,e.bo_no" & _
         " from ig_invhd a,fa_slmas b,ig_area c,ig_area d ,ig_bohd e where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & Trim(Mid(V, 1, 8)) & "' and '" & Trim(Mid(W, 1, 8)) & "' and a.cust_code=b.slcode and b.areacode *=d.area_code and a.despatch_to *=c.area_code and a.inv_no*=e.inv_no and a.inv_type*=e.inv_type", Cnn, adOpenStatic, adLockOptimistic
    If RS2.EOF = True Then
        MsgBox "No Records found for selected Invoice Number", vbInformation, head
        Exit Sub
    End If
    Set rs = New Recordset
    rs.Open "select a.bed_notify,a.aed_notify,b.tariffhead,c.description type,ISNULL(c.bed_per,0) AS bed_per,ISNULL(c.aed_per,0) AS aed_per,ISNULL(c.cess_per,0) AS cess_per,e.description,isnull(b.bundle_wt,1) as bundle from ig_notify a,ig_product b,ig_producttype c,ig_invdt d ,ig_tax e where d.inv_no= '" & RS2(0) & "' and d.inv_type='" & RS2("inv_type") & "' and b.product_code = d.product_code and c.product_type = b.product_type and d.divcode = '" & divcode & "' and b.ltax_code=e.tax_code", Cnn, adOpenStatic, adLockBatchOptimistic
    Set rs1 = New Recordset
    rs1.Open "select divname,add1,add2,isnull(add3,'') as add3,city,rc_no,pincode,phone1,fax,isnull(tngst,0) as tngst,tngstdt,isnull(cgst,0) as cgst,cgstdt,ce_code,range,range_addr1,range_addr2,range_addr3,division,isNull(division_addr1,'') as division_addr1,isNull(division_addr2,'') as division_addr2,isnull(division_addr3,'') as division_addr3 from pp_divmas where divcode='" & divcode & "'", Cnn, adOpenStatic
     Set temprs = New Recordset
    Set RPTV = New Report.ReportView
    Close
    Close #a
    a = FreeFile
    'Open "C:\esi.TXT" For Output As #a
     Open KALFOLDERDATA & "\esi.TXT" For Output As #a

    SR = CStr(pdate) + Space(2)
    pg1 = 1: va = 1
    Set rs1 = New Recordset
    rs1.Open "select divname,add1,add2,isnull(add3,'') as add3,city,rc_no,pincode,phone1,fax,isnull(tngst,0) as tngst,tngstdt,isnull(cgst,0) as cgst,cgstdt,ce_code,range,range_addr1,range_addr2,range_addr3,division,isNull(division_addr1,'') as division_addr1,isNull(division_addr2,'') as division_addr2,isnull(division_addr3,'') as division_addr3,collectorate,pincode from pp_divmas where divcode='" & divcode & "'", Cnn, adOpenStatic
    Sno = 1
    Sub_total = 0: GRAND_TOTAL = 0: cnt = 0: Ct = 0
    Do While Not RS2.EOF
        Print #a, Chr(15) & Space(37) & Chr(27) & "E" & "Invoice for Removal of Excisable Goods From a Factory or Warehouse on Payment of Duty" & Chr(27) & "F"
        Print #a, Space(17) & Chr(27) & "E" & Space(18) & Chr(27) & "F" & Space(2) & "-------------------------------------------------------------------------------------"
        Print #a, Space(2) & "Range   : " & Chr(27) & "E" & Padr(rs1("range"), 17, " ") & Chr(27) & "F" & Space(5) & Chr(27) & "E" & CENTRE("(RULE 52A AND 173G)", 70, " ") & Chr(27) & "F" & Space(15) & "ORGINAL          : For Buyer"
        Print #a, Space(6) & Space(5) & Chr(27) & "E" & Padr(rs1("range_addr1"), 29, " ") & Chr(27) & "F" & Space(30) & "TNGST No.:" & Chr(27) & "E" & Padr(rs1!TNGST, 20, " ") & Chr(27) & "F" & Space(20) & "DUPLICATE        : For Transporter"
        Print #a, Space(6) & Space(5) & Chr(27) & "E" & Padr(rs1("range_addr2") + " " + rs1("range_addr3"), 59, " ") & "CST No.  :" & Chr(27) & "E" & Padr(rs1!cgst, 20, " ") & " / " & Format(rs1!cgstdt, "DD-MM-YYYY") & Chr(27) & "F" & Space(6) & "TRIPLICATE        : For Central Excise"
        Print #a, Space(2) & "Division: " & Chr(27) & "E" & Padr(rs1("DIVISION") & "," & rs1("DIVISION_addr1"), 49, " ") & Chr(27) & "F" & Space(37) & "No. : " & Chr(27) & "E" & Mid(CStr(RS2!inv_no), 3, Len(CStr(RS2!inv_no)) - 2) & Chr(27) & "F" & Space(10) & "QUADRUPLICATE    : For Assessee"
        Print #a, Space(2) & "Name address and Registration No         :  " & Chr(27) & "E" & "M/S. " & Padr(rs1("divname"), 40, " ") & Chr(27) & "F" & Space(7) & "Date: " & Chr(27) & "E" & Format(CStr(RS2!Date), "dd/mm/yyyy") & Chr(27) & "F"
        Print #a, Space(2) & "of the Factory / warehouse                  " & Padr(rs1("add1"), 20, " ")
        Print #a, Space(2) & "                                            " & Padr(rs1("add2"), 20, " ")
        Print #a, Space(2) & "                                            " & Padr(rs1("add3"), 20, " ")
        Print #a, Space(2) & "                                            " & Chr(27) & "E" & Padr("LICENCE NO.: 1/95", 20, " ") & Chr(27) & "F"
        Print #a, Space(2) & "ECC Code No.                             :  "
        Print #a, Space(2) & "Central Excise Code No.                  :  " & rs1("ce_code")
        Print #a, Space(2) & "P.L.A. No.                               :  "
              
        If rs.RecordCount > 0 Then
                Print #a, Space(2) & "Name of the Excisable Commodity          :  " & Chr(27) & "E" & Padr(rs!Type, 50, " ") & Chr(27) & "F" & Space(8) & "Authenticated by"
                Print #a, Space(2) & "                                            " & Space(58) & "For " & Chr(27) & "E" & Padr(rs1("divname"), 40, " ") & Chr(27) & "F"
                Print #a, Space(2) & "Tariff heading No. and Sub-heading No.   :  " & Padr(rs!tariffhead, 60, " ")
                Print #a, Space(2) & "No. and date of Notification under which    " & Padr(rs!bed_notify, 50, " ")
                Print #a, Space(2) & "any concessional rate of duty are claimed:  " & Padr(rs!aed_notify, 50, " ") & Space(8) & Chr(27) & "E" & "Authorised Signatory" & Chr(27) & "F"
        Else
                Print #a, Space(2) & "Name of the Excisable Commodity          :  " & Space(58) & "Authenticated by"
                Print #a, Space(2) & "                                            " & Space(58) & "For " & Chr(27) & "E" & Padr(rs1("divname"), 40, " ") & Chr(27) & "F"
                Print #a, Space(2) & "Tariff heading No. and Sub-heading No.   :  " '& Padr(rs!tariffhead, 60, " ")
                Print #a, Space(2) & "No. and date of Notification under which    " '& Padr(rs!bed_notify, 50, " ")
                Print #a, Space(2) & "any concessional rate of duty are claimed:  " & Space(50) & Space(8) & Chr(27) & "E" & "Authorised Signatory" & Chr(27) & "F"
        End If
           
        Print #a, Space(2) & Chr(218) & String(5, Chr(196)) & Chr(194) & String(44, Chr(196)) & Chr(194) & String(11, Chr(196)) & Chr(194) & String(7, Chr(196)) & Chr(194) & String(2, Chr(196)) & String(14, Chr(196)) & Chr(194) & String(2, Chr(196)) & String(12, Chr(196)) & Chr(194) & String(2, Chr(196)) & String(15, Chr(196)) & Chr(194) & String(12, Chr(196)) & Chr(194) & String(20, Chr(196)) & Chr(191)
        Print #a, Space(2) & Chr(179) & " S.  " & Chr(179) & Space(2) & "              Description and             " & Chr(179) & "   No. &   " & Chr(179) & " Total " & Chr(179) & "     Total      " & Chr(179) & "  Details of  " & Chr(179) & "Assessable value/" & Chr(179) & "            " & Chr(179) & "      Total         " & Chr(179)
        Print #a, Space(2) & Chr(179) & " No. " & Chr(179) & Space(2) & "          Specification of goods          " & Chr(179) & "Description" & Chr(179) & "Qty. of" & Chr(179) & " Value of goods " & Chr(179) & "  deductions/ " & Chr(179) & "  Tariff value   " & Chr(179) & "            " & Chr(179) & "     Assessable     " & Chr(179)
        Print #a, Space(2) & Chr(179) & "     " & Chr(179) & Space(2) & "                                          " & Chr(179) & "of Packages" & Chr(179) & " goods " & Chr(179) & "      Rs.       " & Chr(179) & "  additions   " & Chr(179) & "    per kg.      " & Chr(179) & "Rate of Duty" & Chr(179) & "    Tariff value    " & Chr(179)
        Print #a, Space(2) & Chr(179) & "     " & Chr(179) & Space(2) & "                                          " & Chr(179) & "           " & Chr(179) & "       " & Chr(179) & "                " & Chr(179) & "      Rs.     " & Chr(179) & "       Rs.       " & Chr(179) & "            " & Chr(179) & "         Rs.        " & Chr(179)
        Print #a, Space(2) & Chr(195) & String(5, Chr(196)) & Chr(197) & String(44, Chr(196)) & Chr(197) & String(11, Chr(196)) & Chr(197) & String(7, Chr(196)) & Chr(197) & String(2, Chr(196)) & String(14, Chr(196)) & Chr(197) & String(2, Chr(196)) & String(12, Chr(196)) & Chr(197) & String(2, Chr(196)) & String(15, Chr(196)) & Chr(197) & String(12, Chr(196)) & Chr(197) & String(20, Chr(196)) & Chr(180)
        
        Set rs3 = New Recordset
        rs3.Open "select A.INV_NO,a.product_code,B.DESCRIPTION,SUM(a.packs) PACKS,SUM(a.nett_kgs) nett_kgs,SUM(a.bed_amt)  bed_amt,SUM(a.aed_amt) aed_amt,SUM(a.value)  value ,b.printprefix   from ig_invdt a,ig_product b where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and  a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("inv_no") & "' GROUP BY A.INV_NO,A.PRODUCT_CODE,B.DESCRIPTION,b.printprefix ", Cnn, adOpenStatic, adLockBatchOptimistic
        Dim pp As String
        
        Set newrs = New Recordset
        newrs.Open "SELECT RATE_EX FROM IG_INVDT A WHERE INV_NO='" & rs3("INV_NO") & "' AND A.PRODUCT_CODE ='" & rs3("PRODUCT_CODE") & "' ", Cnn, adOpenStatic, adLockBatchOptimistic
        
        Do While Not rs3.EOF
            Print #a, Space(2) & Chr(179) & Padr(Sno, 5, " ") & Chr(179) & Space(2) & Chr(27) & "E" & Padr(rs3!Description, 33, " ") & Chr(27) & "F" & Space(9) & Chr(179) & Padl(rs3!packs, 11, " ") & Chr(179) & Padl(rs3!Nett_Kgs, 7, " ") & Chr(179) & Padl(Round(INF(rs3!value, 2), 0), 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padl(INF(newrs!rate_ex, 2), 17, " ") & Chr(179) & Padr(Status, 12, " ") & Chr(179) & Chr(27) & "E" & Padl(INF(rs3!value, 2) + "  ", 20, " ") & Chr(27) & "F" & Chr(179)
            Sno = Sno + 1
            Sub_total = rs3!value
            GRAND_TOTAL = GRAND_TOTAL + rs3!value
            Set rs5 = New Recordset
            rs5.Open "select distinct a.product_code,b.description,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,a.aed_per,a.aed_amt,a.value,a.rate_ex,1 as rate_units,d.bo_type,d.bo_no,spack_no,epack_no,d.lot_code,d.pack_year from ig_invdt a,ig_product b,ig_bodt d,ig_bohd e where e.bo_type=d.bo_type and e.bo_no=d.bo_no and e.divcode=a.divcode and e.inv_no=a.inv_no and e.inv_type=a.inv_type and A.divcode=b.divcode AND A.PRODUCT_CODE=B.PRODUCT_CODE AND A.divcode=D.divcode AND A.PRODUCT_CODE=D.PRODUCT_CODE and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & V & "' and '" & W & "'and a.divcode=b.divcode and a.product_code=b.product_code and a.product_code='" & rs3("product_code") & "' and a.inv_no='" & RS2("inv_no") & "'", Cnn, adOpenStatic, adLockBatchOptimistic
            If Not rs5.EOF Then
            Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(INF(RS2("CHARITY"), 2) + "  ", 20, " ") & Chr(179)
            
            Set rsg = New Recordset
            rsg.Open "select distinct a.product_code,d.lot_code from ig_invdt a,ig_product b,ig_bodt d,ig_bohd e where e.bo_type=d.bo_type and e.bo_no=d.bo_no and e.divcode=a.divcode and e.inv_no=a.inv_no and e.inv_type=a.inv_type and A.divcode=b.divcode AND A.PRODUCT_CODE=B.PRODUCT_CODE AND A.divcode=D.divcode AND A.PRODUCT_CODE=D.PRODUCT_CODE and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & V & "' and '" & W & "'and a.divcode=b.divcode and a.product_code=b.product_code and a.product_code='" & rs3("product_code") & "' and a.inv_no='" & RS2("inv_no") & "'", Cnn, adOpenStatic, adLockBatchOptimistic
            
            GLOTCODE = ""
            While Not rsg.EOF
                If GLOTCODE = "" Then
                    GLOTCODE = rsg("lot_code")
                Else
                    GLOTCODE = GLOTCODE + " , " + rsg("lot_code")
                End If
                rsg.MoveNext
            Wend
            Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Space(2) & Chr(27) & "E" & Padr(GLOTCODE, 33, " ") & Chr(27) & "F" & Space(9) & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(12) & Chr(179) & Space(20) & Chr(179)
                        
            pp = IIf(IsNull(rs3("printprefix") & ""), "", Trim(rs3("printprefix")))
            pack_no = " "
            rs5.MoveFirst
            Cwt = IIf(IsNull(rs5("Conewt")), 0, rs5("Conewt"))
            Set rs6 = New Recordset
            rs6.Open "select distinct a.product_code,spack_no,epack_no,d.lot_code,d.pack_year from ig_invdt a,ig_product b,ig_bodt d,ig_bohd e where e.bo_type=d.bo_type and e.bo_no=d.bo_no and e.divcode=a.divcode and e.inv_no=a.inv_no and e.inv_type=a.inv_type and A.divcode=b.divcode AND A.PRODUCT_CODE=B.PRODUCT_CODE AND A.divcode=D.divcode AND A.PRODUCT_CODE=D.PRODUCT_CODE and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & V & "' and '" & W & "'and a.divcode=b.divcode and a.product_code=b.product_code and a.product_code='" & rs3("product_code") & "' and e.bo_no='" & RS2("bo_no") & "'", Cnn, adOpenStatic, adLockBatchOptimistic
            While Not rs6.EOF
                Set rs7 = New Recordset
                rs7.Open "select pack_no from ig_packnos where bo_no not in ('" & RS2("bo_no") & "') and product_code='" & rs6("product_code") & "' and pack_year='" & rs6("pack_year") & "' and lot_code='" & rs6("lot_code") & "' and pack_no between '" & rs6("spack_no") & "' and '" & rs6("epack_no") & "' order by pack_no", Cnn, adOpenStatic
                Set rs8 = New Recordset
                rs8.Open "select pack_no from ig_packnos where divcode='" & divcode & "' and pack_year='" & rs6("pack_year") & "' and product_code='" & rs6("product_code") & "' and lot_code='" & rs6("lot_code") & "' and bo_no='" & RS2("bo_no") & "' and pack_no between '" & rs6("spack_no") & "' and '" & rs6("epack_no") & "' order by pack_no", Cnn, adOpenStatic
                
                If pack_no = " " Then
                    If rs7.RecordCount = 0 Then
                        If rs6("spack_no") = rs6("epack_no") Then
                            pack_no = pp + CStr(rs8("pack_no"))
                        Else
                            pack_no = pp + CStr(rs6("spack_no")) + "-" + pp + CStr(rs6("epack_no"))
                        End If
                    ElseIf rs7.RecordCount > 0 Then
                        cnt = rs8("pack_no") - 1
                        pack_no = pack_no + "-" + pp + CStr(cnt)
                    End If
                Else
                    If rs7.RecordCount = 0 Then
                        If rs6("spack_no") = rs6("epack_no") Then
                            If Ct > 0 Then
                                pack_no = pack_no + "," + CStr(Ct) + "-" + pp + CStr(rs6("spack_no"))
                            Else
                                pack_no = pack_no + "," + pp + CStr(rs6("spack_no"))
                            End If
                            Ct = 0
                        Else
                            pack_no = pack_no + "," + pp + CStr(rs6("spack_no")) + "-" + pp + CStr(rs6("epack_no"))
                        End If
                    ElseIf rs7.RecordCount > 0 Then
                        cnt = rs7("pack_no") - 1
                        Ct = rs7("pack_no") + 1
                        pack_no = pack_no + "," + pp + CStr(rs6("spack_no")) + "-" + pp + CStr(cnt)
                    End If
                End If
                rs6.MoveNext
             Wend
            
            rs5.MoveFirst
            Set RsPackWt = New Recordset
            RsPackWt.Open "SELECT Pack_Wt FROM Ig_Packnos WHERE Divcode = '" & divcode & "' AND Pack_no = '" & rs5("Spack_no") & "'", connectstring, adOpenStatic
            PckWt = IIf(IsNull(RsPackWt(0)), 0, RsPackWt(0))
            
            pack_no1 = Mid(pack_no, 1, 42)
            pack_no2 = Mid(pack_no, 43, 84)
            pack_no3 = Mid(pack_no, 85, 126)
            pack_no4 = Mid(pack_no, 127, 168)
            pack_no5 = Mid(pack_no, 169, 210)
            pack_no6 = Mid(pack_no, 211, 252)
            pack_no7 = Mid(pack_no, 253, 294)
            pack_no8 = Mid(pack_no, 295, 336)
            pack_no9 = Mid(pack_no, 337, 378)
            pack_no10 = Mid(pack_no, 379, 420)
             
            If pack_no1 <> "" Then
                Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(pack_no1)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(12) & Chr(179) & Space(20) & Chr(179) '& Space(10) & Padr(IIf(tcnt <= 1, UNT, " "), 6, " ") '& Space(4) & IIf(tcnt <= 1, "KGS", " ") & Space(5) & "RATE/KG"
            End If
            If pack_no2 <> "" Then
                Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(pack_no2)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(12) & Chr(179) & Space(20) & Chr(179) '& Space(10) & Padr(IIf(tcnt <= 1, UNT, " "), 6, " ") '& Space(4) & IIf(tcnt <= 1, "KGS", " ") & Space(5) & "RATE/KG"
            End If
            If pack_no3 <> "" Then
                Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(pack_no3)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(12) & Chr(179) & Space(20) & Chr(179) '& Space(10) & Padr(IIf(tcnt <= 1, UNT, " "), 6, " ") '& Space(4) & IIf(tcnt <= 1, "KGS", " ") & Space(5) & "RATE/KG"
            End If
            If pack_no4 <> "" Then
                Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(pack_no4)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(12) & Chr(179) & Space(20) & Chr(179) '& Space(10) & Padr(IIf(tcnt <= 1, UNT, " "), 6, " ") '& Space(4) & IIf(tcnt <= 1, "KGS", " ") & Space(5) & "RATE/KG"
            End If
            If pack_no5 <> "" Then
                Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(pack_no5)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(12) & Chr(179) & Space(20) & Chr(179) '& Space(10) & Padr(IIf(tcnt <= 1, UNT, " "), 6, " ") '& Space(4) & IIf(tcnt <= 1, "KGS", " ") & Space(5) & "RATE/KG"
            End If
            If pack_no6 <> "" Then
                Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(pack_no6)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(12) & Chr(179) & Space(20) & Chr(179) '& Space(10) & Padr(IIf(tcnt <= 1, UNT, " "), 6, " ") '& Space(4) & IIf(tcnt <= 1, "KGS", " ") & Space(5) & "RATE/KG"
            End If
            If pack_no7 <> "" Then
                Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(pack_no7)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(12) & Chr(179) & Space(20) & Chr(179) '& Space(10) & Padr(IIf(tcnt <= 1, UNT, " "), 6, " ") '& Space(4) & IIf(tcnt <= 1, "KGS", " ") & Space(5) & "RATE/KG"
            End If
            If pack_no8 <> "" Then
                Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(pack_no8)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(12) & Chr(179) & Space(20) & Chr(179) '& Space(10) & Padr(IIf(tcnt <= 1, UNT, " "), 6, " ") '& Space(4) & IIf(tcnt <= 1, "KGS", " ") & Space(5) & "RATE/KG"
            End If
            If pack_no9 <> "" Then
                Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(pack_no9)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(12) & Chr(179) & Space(20) & Chr(179) '& Space(10) & Padr(IIf(tcnt <= 1, UNT, " "), 6, " ") '& Space(4) & IIf(tcnt <= 1, "KGS", " ") & Space(5) & "RATE/KG"
            End If
            If pack_no10 <> "" Then
                Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(pack_no10)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(12) & Chr(179) & Space(20) & Chr(179) '& Space(10) & Padr(IIf(tcnt <= 1, UNT, " "), 6, " ") '& Space(4) & IIf(tcnt <= 1, "KGS", " ") & Space(5) & "RATE/KG"
            End If
                         
            If Len(pack_no11) > 0 Then
                   MsgBox "Unable to print all the Pack Nos.", vbOKOnly, "Kalsofte"
               End If
               If RS2("FREIGHT") > 0 Then
                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padl(" ", 11, " ") & Chr(179) & Padl("  ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(INF(RS2("freight"), 2) + "  ", 20, " ") & Chr(179)
               Else
                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padl(" ", 11, " ") & Chr(179) & Padl(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
               End If
            Else
                Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(INF(RS2("CHARITY"), 2) + "  ", 20, " ") & Chr(179)
            If RS2("FREIGHT") > 0 Then
               Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr("", 33, " ") & Space(9) & Chr(179) & Padl(" ", 11, " ") & Chr(179) & Padl(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(INF(RS2("freight"), 2) + "  ", 20, " ") & Chr(179)
            Else
               Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr("", 33, " ") & Space(9) & Chr(179) & Padl(" ", 11, " ") & Chr(179) & Padl(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
            End If
            End If
        rs3.MoveNext
        Loop
        For I = 1 To 3 - rs3.RecordCount
          Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
          Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
          Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
          Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
        Next I
            'Set rs5 = New Recordset
            'rs5.Open "select distinct a.product_code,b.description,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,a.aed_per,a.aed_amt,a.value,a.rate_ex,1 as rate_units,d.bo_type,d.bo_no,spack_no,epack_no,d.lot_code,d.pack_year from ig_invdt a,ig_product b,ig_bodt d,ig_bohd e where e.bo_type=d.bo_type and e.bo_no=d.bo_no and e.divcode=a.divcode and e.inv_no=a.inv_no and e.inv_type=a.inv_type and A.divcode=b.divcode AND A.PRODUCT_CODE=B.PRODUCT_CODE AND A.divcode=D.divcode AND A.PRODUCT_CODE=D.PRODUCT_CODE and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & V & "' and '" & W & "'and a.divcode=b.divcode and a.product_code=b.product_code and a.product_code='" & rs3("product_code") & "' and a.inv_no='" & rs2("inv_no") & "'", cnn, adOpenStatic, adLockBatchOptimistic
            
                If RS2("INS") > 0 Then
                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr("  ", 12, " ") & Chr(179) & Padl(INF(RS2("INS"), 2) + "  ", 20, " ") & Chr(179)
                Else
                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
                End If
             Sub_total = Sub_total + Val(RS2("freight")) + Val(RS2("CHARITY")) + Val(RS2("INS"))
             GRAND_TOTAL = GRAND_TOTAL + Val(RS2("freight")) + Val(RS2("CHARITY")) + Val(RS2("INS"))
'             If Not rs5.EOF Then rs5.MoveNext
'             If Not rs5.EOF Then Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(Status, 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'             If Not rs5.EOF Then rs5.MoveNext
'             If rs5.EOF = True Then
'              Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr("", 12, " ") & Chr(179) & Padr("", 20, Chr(196)) & Chr(179)
'              Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr("", 12, " ") & Chr(179) & Padl(INF(Sub_total, 2) + "  ", 20, " ") & Chr(179)
'              Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr("", 12, " ") & Chr(179) & Padr(" ", 20, " ") & Chr(179)
'              If rs2("BED_AMT") > 0 Then
'                    'Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(Format(Round(rs3("bed_amt"), 0), "#0.00"), 20, " ") & Chr(179)
'              Else
'                    If rs.RecordCount > 0 Then
'                        Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'                    Else
'                        Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'                    End If
'              End If
'             Else
'                    If rs.RecordCount > 0 Then
'                        Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(Val(Format(Round(rs3("bed_amt"), 0), "#0.00")) + "  ", 20, " ") & Chr(179)
'                    Else
'                        Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(Format(Round(rs3("bed_amt"), 0), "#0.00") + "  ", 20, " ") & Chr(179)
'                    End If
'                 End If
'             Sub_total = Sub_total + Val(Round(rs3("bed_amt"), 0))
'             GRAND_TOTAL = GRAND_TOTAL + Val(Round(rs3("bed_amt"), 0))
'             If Not rs5.EOF Then rs5.MoveNext
'             If rs5.EOF = True Then
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'             Else
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'             End If
'             If Not rs5.EOF Then rs5.MoveNext
'             If rs5.EOF = True Then
'                Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'             Else
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'             End If
'             If Not rs5.EOF Then rs5.MoveNext
'             If rs5.EOF = True Then
'
'                If rs3("AED_AMT") > 0 Then
'                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(INF(Round(rs3("aed_amt"), 0), 2), 20, " ") & Chr(179)
'                Else
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'                End If
'             Else
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr("AED(ST)", 12, " ") & Chr(179) & Padl(Val(Round(INF(rs3("aed_amt"), 2), 2)), 20, " ") & Chr(179)
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(INF(Round(rs3("aed_amt"), 2), 2), 20, " ") & Chr(179)
'             End If
             'Sub_total = Sub_total + Round(rs2("aed_amt"), 0)
             GRAND_TOTAL = GRAND_TOTAL + Round(RS2("aed_amt"), 0) + Round(RS2("bed_amt"), 0)
'             If Not rs5.EOF Then rs5.MoveNext
'             If rs5.EOF = True Then
'                If rs.RecordCount > 0 Then
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'                Else
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'                End If
'             Else
'                If rs.RecordCount > 0 Then
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'                Else
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'                End If
'             End If
'             If Not rs5.EOF Then rs5.MoveNext
'             If rs5.EOF = True Then
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'             Else
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'             End If
'             If Not rs5.EOF Then rs5.MoveNext
            ' If rs5.EOF = True Then
                If RS2("CESS_AMT") > 0 Then
                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(INF(RS2("cess_amt"), 2) + "  ", 20, " ") & Chr(179)
                Else
                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
                End If
             'Else
             '    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(INF(rs2("cess_amt"), 2) + "  ", 20, " ") & Chr(179)
            ' End If
            'If Not rs5.EOF Then rs5.MoveNext
             'If rs5.EOF = True Then
                 'If rs.RecordCount > 0 Then
'                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(Status, 20, " ") & Chr(179)
'                    Else
'                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(Status, 20, " ") & Chr(179)
'                 End If
            ' Else
                If rs.RecordCount > 0 Then
                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(CStr(rs!CESS_PER) + "%", 12, " ") & Chr(179) & Padl(Status, 20, " ") & Chr(179)
                Else
                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(Status, 20, " ") & Chr(179)
                End If
             'End If
             Sub_total = Sub_total + Round(RS2("cess_amt"), 2)
             GRAND_TOTAL = GRAND_TOTAL + Round(RS2("cess_amt"), 2)
             Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr("", 20, Chr(196)) & Chr(179)
             Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr("SUB TOTAL", 12, " ") & Chr(179) & Chr(27) & "E" & Padl(INF(Sub_total, 2) + "  ", 20, " ") & Chr(27) & "F" & Chr(179)
             'Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
             If RS2("INS") > 0 Then
                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr("  ", 12, " ") & Chr(179) & Padl(INF(RS2("INS"), 2) + "  ", 20, " ") & Chr(179)
                Else
                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
                End If
             If RS2("aed_amt") > 0 Then
                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr("  ", 12, " ") & Chr(179) & Padl(INF(RS2("aed_amt"), 2) + "  ", 20, " ") & Chr(179)
                Else
                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
                End If
             If RS2("bed_amt") > 0 Then
                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr("  ", 12, " ") & Chr(179) & Padl(INF(RS2("bed_amt"), 2) + "  ", 20, " ") & Chr(179)
                Else
                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
                End If
             If RS2("tax_amt") > 0 Then
                Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(INF(RS2("tax_amt"), 2) + "  ", 20, " ") & Chr(179)
             Else
                Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
             End If
             GRAND_TOTAL = GRAND_TOTAL + Round(RS2("tax_amt"), 2)
             'Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'             rs3.MoveNext
'        Loop
        Print #a, Space(2) & Chr(179) & Space(5) & Chr(195) & String(44, Chr(196)) & Chr(193) & String(11, Chr(196)) & Chr(193) & String(7, Chr(196)) & Chr(193) & String(2, Chr(196)) & String(14, Chr(196)) & Chr(193) & String(2, Chr(196)) & String(12, Chr(196)) & Chr(193) & String(2, Chr(196)) & String(15, Chr(196)) & Chr(180) & Space(12) & Chr(195) & String(20, Chr(196)) & Chr(180)
        Print #a, Space(2) & Chr(179) & "     " & Chr(179) & Space(2) & Padr(Num_To_Word((INF(Round(GRAND_TOTAL, 0), 2))), 112, " ") & Chr(179) & Padr("GRAND TOTAL", 12, " ") & Chr(179) & Chr(27) & "E" & Padl((INF(Round(GRAND_TOTAL, 0), 2)) + "  ", 20, " ") & Chr(27) & "F" & Chr(179)
        Print #a, Space(2) & Chr(192) & String(5, Chr(196)) & Chr(193) & String(45, Chr(196)) & String(12, Chr(196)) & String(10, Chr(196)) & String(13, Chr(196)) & String(2, Chr(196)) & String(15, Chr(196)) & String(15, Chr(196)) & String(2, Chr(196)) & Chr(193) & String(12, Chr(196)) & Chr(193) & String(20, Chr(196)) & Chr(217)
        Set rs4 = New Recordset
        rs4.Open "select slname,add1,add2,isnull(add3,'') as add3,city,pin,isnull(tngst,'') as tngst,isnull(ecc,' ') as ecc,isnull(cgst,'')as cgst,cgstdt from fa_slmas where slcode='" & RS2("cust_code") & "'", Cnn, adOpenStatic
        If RS2!aed_amt + RS2!bed_amt > 0 Then
            Print #a, Space(2) & "TOTAL DUTY PAYABLE Rs." & Chr(27) & "E" & Padr(Format(RS2!aed_amt + RS2!bed_amt, "#.00"), 20, " ") & Chr(27) & "F" & Space(5) & "(In Words)" & Chr(27) & "E" & Num_To_Word(RS2!aed_amt + RS2!bed_amt) & Chr(27) & "F"
        Else
            Print #a, Space(2) & "TOTAL DUTY PAYABLE Rs."
        End If
        Print #a, Space(2) & String(155, Chr(196))
        Print #a, Space(2) & "S.No. and Date of Debit entry for duty in PLA/RG 23 A Part II/RG 23 C Part II" & Space(6) & "Name and address of the Consignee"
        Print #a, Space(2) & "............................................................................." & Space(6) & Chr(27) & "E" & rs4("slname") & Chr(27) & "F"
        Print #a, Space(2) & "Mode of Transport and Motor Vehicle Registration No. " & Chr(27) & "E" & Padr(RS2("vehicle_no"), 24, " ") & Chr(27) & "F" & Space(6) & Chr(27) & "E" & rs4("add1") & Chr(27) & "F"
        Print #a, Space(2) & "............................................................................." & Space(6) & Chr(27) & "E" & rs4("add2") & Chr(27) & "F"
        Print #a, Space(2) & "Date and Time of issue of invoice." & Chr(27) & "E" & Padr(Format(RS2("date"), "dd/mm/yyyy"), 10, " ") & " @ " & Padr(CStr(RS2("pre_time")), 30, " ") & Space(6) & Padr(rs4("add3"), 30, " ") & Chr(27) & "F" & "ECC No : " & rs4("ecc")
        Print #a, Space(2) & "Date and Time of Removal of goods." & Chr(27) & "E" & Padr(Format(RS2("date"), "dd/mm/yyyy"), 10, " ") & " @ " & Padr(CStr(RS2("rem_time")), 30, " ") & Chr(27) & "F" & Space(6) & "TIN NO. :" & Chr(27) & "E" & Padr(rs4("tngst"), 19, " ") & Chr(27) & "F" & "CST NO.:" & Chr(27) & "E" & rs4("cgst") & " / " & (IIf(IsNull(rs4("cgstdt")) = True, " ", Format(rs4("cgstdt"), "dd-mm-yyyy"))) & Chr(27) & "F"
        Print #a, Space(2) & "Order No. " & Padr(RS2!ordrefno, 11, " ") & "Date " & Padr(RS2!ordrefno, 12, " ") & "Certified that the particulars given above are true and correct and the amount indicated represents the price actually"
        Print #a, Space(2) & "D.C. No.  ........... Date ..........." & "charged and that there is no flow additional consideration directly or indirectly from the buyer (or) Certified that "
        Print #a, Space(2) & "Documents thro ......................." & "the particulars  given above are true and coreect and the amount indicated is provisional as  additional consideration "
        Print #a, Space(2) & "                                      " & "will be received from the buyer on account of."
        Print #a, Space(2) & "                                      " & "                                                                 Signature of the Licence or his Authorised Agent"
        Print #a, Space(2) & "                                      " & "                                                                 For" & Chr(27) & "E" & Padr(rs1("divname"), 40, " ") & Chr(27) & "F"
        Print #a,
        Print #a,
        Print #a, Space(2) & Chr(27) & "E" & "    Prepared By                       " & "                  Checked By                         AUTHORISED SIGNATORY" & Chr(27) & "F"
        GRAND_TOTAL = 0
        RS2.MoveNext
        Print #a,
        Print #a, Chr(12)
    Loop
 
    Close #a
'    Open "c:\notnot.bat" For Output As #a
'    Print #a, "cd\"
'    Print #a, "c:"
'    Print #a, "cd\"
'    Print #a, "type esi.txt>prn"
'    Close
'    RPTV.txtfile = "c:\esi.txt"
'    RPTV.Batfile = "c:\notnot.bat"
    a = FreeFile
    Call KALBATPROCESS("notnot")
er1:
    If Err.Number = 3021 Then
        MsgBox "Please enter the family details for this employee", vbInformation, head
        Close
    End If
    
End Sub

Public Sub Inv_PrePrintForm11(U As String, V As String, W As String, rh As String, ln As String)
On Error Resume Next
Dim rs1, RS2, rs3, rs4, rs5, rs7, RsPackWt As Recordset
Dim rup1, rup2, rup3, rup4 As String
Dim X, crdate, crdate1, descrip, pack, memtax, tmpk, ccc, ccc1 As String
Set Cnn = New Connection
Cnn.Open connectstring
Dim tot1, tot, tot2, tot3 As Double
Dim lph, lpc, lpd, lp, va, Sno, lsp, lep, blp, sp, pagecount As Integer
Dim pack_no, pack_no1, pack_no2, pack_no3, pack_no4 As String
Dim pack_no5, pack_no6, pack_no7, pack_no8, pack_no9, pack_no10, pack_no11 As String
Dim Cwt, PckWt
pagecount = 0
    Set Cnn = New Connection
    Cnn.Open connectstring
    Set RS2 = New Recordset
    RS2.Open "select a.inv_no,a.cess_amt,isnull(a.freight,0) as freight,a.ins_amt AS INS ,a.cex_inv_no,a.date,a.cust_code,a.matl_value,a.charity AS CHARITY,a.bed_amt,a.aed_amt,a.tax_amt,a.lsc_amt,a.total_amt,b.slname,isnull(b.cgst,0) as cgst,b.cgstdt,b.add1,isnull(b.add2,'') as add2,isnull(b.add3,'') as add3,c.name as city,a.cons_add1,a.cons_add2,a.cons_add3,a.cons_add4,isnull(a.lr_no,0) as lr_no,a.lr_date,a.pre_time,a.rem_time,a.vehicle_no,a.pla_no,a.rg23a_no,a.rg23c_no,a.rnd_off,a.cess_per,a.inv_type,a.date,a.vehicle_no,a.pre_time,a.rem_time,e.ordrefno,e.ordredate" & _
         " from ig_invhd a,fa_slmas b,ig_area c,ig_area d ,ig_bohd e where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & Trim(Mid(V, 1, 8)) & "' and '" & Trim(Mid(W, 1, 8)) & "' and a.cust_code=b.slcode and b.areacode *=d.area_code and a.despatch_to *=c.area_code and a.inv_no*=e.inv_no and a.inv_type*=e.inv_type", Cnn, adOpenStatic, adLockOptimistic
    If RS2.EOF = True Then
        MsgBox "No Records found for selected Invoice Number", vbInformation, head
        Exit Sub
    End If
    Set rs = New Recordset
    rs.Open "select a.bed_notify,a.aed_notify,b.tariffhead,c.description type,ISNULL(c.bed_per,0) AS bed_per,ISNULL(c.aed_per,0) AS aed_per,ISNULL(c.cess_per,0) AS cess_per,e.description,isnull(b.bundle_wt,1) as bundle from ig_notify a,ig_product b,ig_producttype c,ig_invdt d ,ig_tax e where d.inv_no= '" & RS2(0) & "' and d.inv_type='" & RS2("inv_type") & "' and b.product_code = d.product_code and c.product_type = b.product_type and d.divcode = '" & divcode & "' and b.ltax_code=e.tax_code", Cnn, adOpenStatic, adLockBatchOptimistic
    Set rs1 = New Recordset
    rs1.Open "select divname,add1,add2,isnull(add3,'') as add3,city,rc_no,pincode,phone1,fax,isnull(tngst,0) as tngst,tngstdt,isnull(cgst,0) as cgst,cgstdt,ce_code,isnull(excode,'')as excode,range,range_addr1,range_addr2,range_addr3,division,isNull(division_addr1,'') as division_addr1,isNull(division_addr2,'') as division_addr2,isnull(division_addr3,'') as division_addr3 from pp_divmas where divcode='" & divcode & "'", Cnn, adOpenStatic
     Set temprs = New Recordset
    Set RPTV = New Report.ReportView
    Close
    Close #a
    a = FreeFile
   ' Open "C:\esi.TXT" For Output As #a
    Open KALFOLDERDATA & "\esi.TXT" For Output As #a
    SR = CStr(pdate) + Space(2)
    pg1 = 1
    va = 1
    Set rs1 = New Recordset
    rs1.Open "select divname,add1,add2,isnull(add3,'') as add3,city,rc_no,pincode,phone1,fax,isnull(tngst,0) as tngst,tngstdt,isnull(cgst,0) as cgst,cgstdt,ce_code,isnull(excode,'') as excode,range,range_addr1,range_addr2,range_addr3,division,isNull(division_addr1,'') as division_addr1,isNull(division_addr2,'') as division_addr2,isnull(division_addr3,'') as division_addr3,collectorate,pincode from pp_divmas where divcode='" & divcode & "'", Cnn, adOpenStatic
    Sno = 1
    Sub_total = 0
    GRAND_TOTAL = 0
'**************************
    Do While Not RS2.EOF
        Print #a, Chr(15) & Space(37) & Chr(27) & "E" & "Invoice for Removal of Excisable Goods From a Factory or Warehouse Without Payment of Duty" & Chr(27) & "F"
        Print #a, Space(17) & Chr(27) & "E" & Space(18) & Chr(27) & "F" & Space(2) & "------------------------------------------------------------------------------------------"
        Print #a, Space(2) & "Range   : " & Chr(27) & "E" & Padr(rs1("range"), 17, " ") & Chr(27) & "F" & Space(11) & Chr(27) & "E" & CENTRE("(RULE 52A AND 173G)", 70, " ") & Chr(27) & "F" & Space(5) & "ORIGINAL         : For Buyer"
        Print #a, Space(2) & "Division: " & Chr(27) & "E" & Padr(rs1("range_addr1"), 29, " ") & Chr(27) & "F" & Space(25) & "TIN NO.:" & Chr(27) & "E" & Padr("33952160729", 20, " ") & Chr(27) & "F" & Space(22) & "DUPLICATE        : For Transporter"
        Print #a, Space(6) & Space(2) & Padr(rs1("range_addr2") + " " + rs1("range_addr3"), 58, " ") & "CST No.:" & Chr(27) & "E" & Padr("590263", 6, " ") & " / " & Format(rs1!cgstdt, "DD-MM-YYYY") & Chr(27) & "F" & Space(23) & "TRIPLICATE       : For Central Excise"
        Print #a, Space(6) & Space(3) & Padr(rs1("DIVISION") & rs1("DIVISION_addr1"), 49, " ") & Chr(27) & "F" & Space(37) & "No. : " & Chr(27) & "E" & Mid(CStr(RS2!inv_no), 3, Len(CStr(RS2!inv_no)) - 2) & Chr(27) & "F" & Space(9) & "QUADRUPLICATE    : For Assessee"
        Print #a, Space(2) & "Name address and Registration No         :  " & Chr(27) & "E" & "M/S. " & Padr(rs1("divname"), 40, " ") & Chr(27) & "F" & Space(4) & "Date: " & Chr(27) & "E" & Format(CStr(RS2!Date), "dd/mm/yyyy") & Chr(27) & "F"
        Print #a, Space(2) & "of the Factory / warehouse                  " & Padr(rs1("add1"), 35, " ")
        Print #a, Space(2) & "                                            " & Padr(rs1("add2"), 35, " ")
        Print #a, Space(2) & "                                            " & Padr(rs1("add3"), 35, " ")
       ' Print #a, Space(2) & "                                            " & RS1("city") & " - " & RS1!pincode
        Print #a, Space(2) & "                                            " & Chr(27) & "E" & Padr("LICENSE NO.: 1/95", 20, " ") & Chr(27) & "F"
        Print #a, Space(2) & "ECC Code No./C.Ex. Rc No.                :  " & rs1("excode")
        Print #a, Space(2) & "Central Excise Code No.                  :  " & rs1("ce_code")
        Print #a, Space(2) & "P.L.A. No.                               :  "
              
        If rs.RecordCount > 0 Then
                Print #a, Space(2) & "Name of the Excisable Commodity          :  " & Chr(27) & "E" & Padr(rs!Type, 50, " ") & Chr(27) & "F" & Space(21) & "Authenticated by"
                Print #a, Space(2) & "                                            " & Space(71) & "For " & Chr(27) & "E" & Padr(rs1("divname"), 40, " ") & Chr(27) & "F"
                Print #a, Space(2) & "Tariff heading No. and Sub-heading No.   :  " & Padr(rs!tariffhead, 60, " ")
                Print #a,
                Print #a, Space(2) & "No. and date of Notification under which    " & Padr(rs!bed_notify, 50, " ")
                Print #a, Space(2) & "any concessional rate of duty are claimed:  " & Padr(rs!aed_notify, 50, " ") & Space(21) & Chr(27) & "E" & "Authorised Signatory" & Chr(27) & "F"
        Else
                Print #a, Space(2) & "Name of the Excisable Commodity          :  " & Chr(27); "E" + Space(50) + Space(21) & "Authenticated by" + Chr(27) + "F"
                Print #a, Space(2) & "                                            " & Space(71) & "For " & Chr(27) & "E" & Padr(rs1("divname"), 40, " ") & Chr(27) & "F"
                Print #a, Space(2) & "Tariff heading No. and Sub-heading No.   :  " '& Padr(rs!tariffhead, 60, " ")
                Print #a,
                Print #a, Space(2) & "No. and date of Notification under which    " '& Padr(rs!bed_notify, 50, " ")
                Print #a, Space(2) & "any concessional rate of duty are claimed:  " & Space(50) & Space(21) & Chr(27) & "E" & "Authorised Signatory" & Chr(27) & "F"
        End If
        Print #a, Space(2) & Chr(218) & String(5, Chr(196)) & Chr(194) & String(44, Chr(196)) & Chr(194) & String(11, Chr(196)) & Chr(194) & String(7, Chr(196)) & Chr(194) & String(2, Chr(196)) & String(14, Chr(196)) & Chr(194) & String(2, Chr(196)) & String(12, Chr(196)) & Chr(194) & String(2, Chr(196)) & String(15, Chr(196)) & Chr(194) & String(33, Chr(196)) & Chr(191)
        Print #a, Space(2) & Chr(179) & " S.  " & Chr(179) & Space(2) & "              Description and             " & Chr(179) & "   No. &   " & Chr(179) & " Total " & Chr(179) & "     Total      " & Chr(179) & "  Details of  " & Chr(179) & "Assessable value/" & Chr(179) & "            Total                " & Chr(179)
        Print #a, Space(2) & Chr(179) & " No. " & Chr(179) & Space(2) & "          Specification of goods          " & Chr(179) & "Description" & Chr(179) & "Qty. of" & Chr(179) & " Value of goods " & Chr(179) & "  deductions/ " & Chr(179) & "  Tariff value   " & Chr(179) & "           Assessable            " & Chr(179)
        Print #a, Space(2) & Chr(179) & "     " & Chr(179) & Space(2) & "                                          " & Chr(179) & "of Packages" & Chr(179) & " goods " & Chr(179) & "      Rs.       " & Chr(179) & "  additions   " & Chr(179) & "    per kg.      " & Chr(179) & "          Tariff value           " & Chr(179)
        Print #a, Space(2) & Chr(179) & "     " & Chr(179) & Space(2) & "                                          " & Chr(179) & "           " & Chr(179) & "       " & Chr(179) & "                " & Chr(179) & "      Rs.     " & Chr(179) & "       Rs.       " & Chr(179) & "               Rs.               " & Chr(179)
        Print #a, Space(2) & Chr(195) & String(5, Chr(196)) & Chr(197) & String(44, Chr(196)) & Chr(197) & String(11, Chr(196)) & Chr(197) & String(7, Chr(196)) & Chr(197) & String(2, Chr(196)) & String(14, Chr(196)) & Chr(197) & String(2, Chr(196)) & String(12, Chr(196)) & Chr(197) & String(2, Chr(196)) & String(15, Chr(196)) & Chr(197) & String(33, Chr(196)) & Chr(180)
       
        Set rs3 = New Recordset
        'rs3.Open "select distinct a.product_code,b.description,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,ISNULL(a.aed_per,0) AS aed_per,a.aed_amt,a.value,a.rate_ex,a.tax_per,a.lsc_per from ig_invdt a,ig_product b,ig_bodt d where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(u, 1, 2)) & "' and inv_no between '" & v & "' and '" & w & "'and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & rs2("inv_no") & "'", cnn, adOpenStatic, adLockBatchOptimistic
        rs3.Open "select A.INV_NO,a.rate_ex,a.product_code,B.DESCRIPTION,SUM(a.packs) PACKS,SUM(a.nett_kgs) nett_kgs,SUM(a.bed_amt)  bed_amt,SUM(a.aed_amt) aed_amt,SUM(a.value)  value    from ig_invdt a,ig_product b where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and  a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("inv_no") & "' GROUP BY A.INV_NO,A.PRODUCT_CODE,B.DESCRIPTION,a.rate_ex ", Cnn, adOpenStatic, adLockBatchOptimistic
        
        Set newrs = New Recordset
        newrs.Open "SELECT RATE_EX FROM IG_INVDT A WHERE INV_NO='" & rs3("INV_NO") & "' AND A.PRODUCT_CODE ='" & rs3("PRODUCT_CODE") & "' ", Cnn, adOpenStatic, adLockBatchOptimistic
        lineCnt = 0
       Do While Not rs3.EOF
            'Print #a, Space(2) & Chr(179) & Padr(sno, 5, " ") & Chr(179) & Space(2) & Chr(27) & "E" & Padr(rs3!Description, 33, " ") & Chr(27) & "F" & Space(9) & Chr(179) & Padl(rs3!PACKS, 11, " ") & Chr(179) & Padl(rs3!nett_kgs, 7, " ") & Chr(179) & Padl(Round(INF(rs3!value, 2), 0), 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padl(INF(newrs!rate_ex, 2), 17, " ") & Chr(179) & Padr(Status, 12, " ") & Chr(179) & Chr(27) & "E" & Padl(INF(rs3!value, 2) + "  ", 20, " ") & Chr(27) & "F" & Chr(179)
            Print #a, Space(2) & Chr(179) & Padr(Sno, 5, " ") & Chr(179) & Space(2) & Chr(27) & "E" & Padr(rs3!Description, 33, " ") & Chr(27) & "F" & Space(9) & Chr(179) & Padl(rs3!packs, 11, " ") & Chr(179) & Padl(rs3!Nett_Kgs, 7, " ") & Chr(179) & Padl(Round(INF(rs3!value, 2), 0), 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padl(INF(rs3!rate_ex, 2), 17, " ") & Chr(179) & Chr(27) & "E" & Padl(INF(rs3!value, 2) + "  ", 33, " ") & Chr(27) & "F" & Chr(179)
            Sno = Sno + 1
            lineCnt = lineCnt + 1
            Sub_total = rs3!value
            GRAND_TOTAL = GRAND_TOTAL + rs3!value
            Set rs5 = New Recordset
            'rs5.Open "select distinct a.product_code,b.description,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,a.aed_per,a.aed_amt,a.value,a.rate_ex,1 as rate_units,d.bo_type,d.bo_no,spack_no,epack_no from ig_invdt a,ig_product b,ig_bodt d,ig_bohd e where e.bo_type=d.bo_type and e.bo_no=d.bo_no and e.divcode=a.divcode and e.inv_no=a.inv_no and e.inv_type=a.inv_type and A.divcode=b.divcode AND A.PRODUCT_CODE=B.PRODUCT_CODE AND A.divcode=D.divcode AND A.PRODUCT_CODE=D.PRODUCT_CODE and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(u, 1, 2)) & "' and a.inv_no between '" & v & "' and '" & w & "'and a.divcode=b.divcode and a.product_code=b.product_code and a.product_code='" & rs3("product_code") & "' and a.inv_no='" & rs2("inv_no") & "'", cnn, adOpenStatic, adLockBatchOptimistic
            rs5.Open "select distinct a.product_code,b.description,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,a.aed_per,a.aed_amt,a.value,a.rate_ex,1 as rate_units,d.bo_type,d.bo_no from ig_invdt a,ig_product b,ig_bodt d,ig_bohd e where e.bo_type=d.bo_type and e.bo_no=d.bo_no and e.divcode=a.divcode and e.inv_no=a.inv_no and e.inv_type=a.inv_type and A.divcode=b.divcode AND A.PRODUCT_CODE=B.PRODUCT_CODE AND A.divcode=D.divcode AND A.PRODUCT_CODE=D.PRODUCT_CODE and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & V & "' and '" & W & "'and a.divcode=b.divcode and a.product_code=b.product_code and a.product_code='" & rs3("product_code") & "' and a.inv_no='" & RS2("inv_no") & "'", Cnn, adOpenStatic, adLockBatchOptimistic
            Set rs7 = New Recordset
            rs7.Open " SELECT spack_no,epack_no FROM IG_BODT where product_code='" & rs3("product_code") & "' and BO_NO='" & rs5("bo_no") & "'AND BO_TYPE='" & rs5("bo_type") & "' ORDER BY SPACK_NO", Cnn, adOpenStatic, adLockBatchOptimistic
            Set rsg = New Recordset
            rsg.Open "select distinct a.product_code,d.lot_code from ig_invdt a,ig_product b,ig_bodt d,ig_bohd e where e.bo_type=d.bo_type and e.bo_no=d.bo_no and e.divcode=a.divcode and e.inv_no=a.inv_no and e.inv_type=a.inv_type and A.divcode=b.divcode AND A.PRODUCT_CODE=B.PRODUCT_CODE AND A.divcode=D.divcode AND A.PRODUCT_CODE=D.PRODUCT_CODE and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & V & "' and '" & W & "'and a.divcode=b.divcode and a.product_code=b.product_code and a.product_code='" & rs3("product_code") & "' and a.inv_no='" & RS2("inv_no") & "'", Cnn, adOpenStatic, adLockBatchOptimistic
            
            GLOTCODE = ""
            While Not rsg.EOF
                If GLOTCODE = "" Then
                    GLOTCODE = rsg("lot_code")
                Else
                    GLOTCODE = GLOTCODE + " , " + rsg("lot_code")
                End If
                rsg.MoveNext
            Wend
            Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Space(2) & Chr(27) & "E" & Padr(GLOTCODE, 33, " ") & Chr(27) & "F" & Space(9) & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Chr(27) & "E" & Space(33) & Chr(27) & "F" & Chr(179)
            If Not rs5.EOF Then
            'double row in speification
             pack_no = " "
            rs7.MoveFirst
            Cwt = IIf(IsNull(rs5("Conewt")), 0, rs5("Conewt"))
            While Not rs7.EOF
              
                If pack_no = " " Then
                    If rs7("spack_no") = rs7("epack_no") Then
                        pack_no = CStr(rs7("spack_no"))
                    ElseIf rs7("spack_no") <> rs7("epack_no") Then
                        pack_no = CStr(rs7("spack_no")) & "-" & CStr(rs7("epack_no"))
                    End If
                Else
                    If CStr(rs7("spack_no")) = rs7("epack_no") Then
                        pack_no = pack_no & "," & CStr(rs7("spack_no"))
                    ElseIf rs7("spack_no") <> rs7("epack_no") Then
                        pack_no = pack_no & "," & CStr(rs7("spack_no")) & "-" & CStr(rs7("epack_no"))
                    End If
                End If
                 rs7.MoveNext
             Wend
            
            rs5.MoveFirst
            Set RsPackWt = New Recordset
            RsPackWt.Open "SELECT Pack_Wt FROM Ig_Packnos WHERE Divcode = '" & divcode & "' AND Pack_no = '" & rs5("Spack_no") & "'", connectstring, adOpenStatic
            PckWt = IIf(IsNull(RsPackWt(0)), 0, RsPackWt(0))
                     
            ''pack_no = pack_no & "."
            
            tmpk = pack_no
            pack_no1 = Left(tmpk, 65)
            tmpk = Mid(tmpk, 66, Len(tmpk))
            pack_no2 = Left(tmpk, 65)
            tmpk = Mid(tmpk, 66, Len(tmpk))
            pack_no3 = Left(tmpk, 65)
            tmpk = Mid(tmpk, 66, Len(tmpk))
            pack_no4 = Left(tmpk, 65)
            tmpk = Mid(tmpk, 66, Len(tmpk))
            pack_no5 = Left(tmpk, 65)
            tmpk = Mid(tmpk, 66, Len(tmpk))
            pack_no6 = Left(tmpk, 65)
            tmpk = Mid(tmpk, 66, Len(tmpk))
            pack_no7 = Left(tmpk, 65)
            tmpk = Mid(tmpk, 66, Len(tmpk))
            pack_no8 = Left(tmpk, 65)
            tmpk = Mid(tmpk, 66, Len(tmpk))
            pack_no9 = Left(tmpk, 65)
            tmpk = Mid(tmpk, 66, Len(tmpk))
            pack_no10 = Left(tmpk, 65)
            tmpk = Mid(tmpk, 66, Len(tmpk))
            lpd = 0
            tcnt = 0
            str1 = ""
            str2 = ""
            str3 = ""
            str4 = ""
            str5 = ""
            temp_str1 = ""
            temp_str2 = ""
            temp_str3 = ""
            temp_str4 = ""
            temp_str5 = ""
            
            If Len(pack_no) > 0 Then
''                str1 = Left(pack_no, 45)
''                ''aaa = Right(str1, InStrRev(pack_no1, ","))
''                If InStrRev(str1, ",") > 0 Then
''                    str1 = Mid$(str1, 1, InStrRev(str1, ","))
''                Else
''                    str1 = str1
''                End If
                str1 = Left(Mid$(pack_no, 1, IIf(InStrRev(pack_no, ",") > 0, InStrRev(pack_no, ","), Len(pack_no))), 45)
                str1 = IIf(Len(str1) < 40, str1, Mid$(str1, 1, IIf(InStrRev(str1, ",") > 0, InStrRev(str1, ",") - 1, Len(str1))))
                str2 = Left(Mid$(pack_no, Len(str1) + 1, IIf(InStrRev(pack_no, ",") > 0, InStrRev(pack_no, ","), Len(pack_no))), 45)
                str2 = IIf(Len(str2) < 40, str2, Mid$(str2, 1, IIf(InStrRev(str2, ",") > 0, InStrRev(str2, ",") - 1, Len(str2))))
                str3 = Left(Mid$(pack_no, Len(str1) + 1 + Len(str2) + 1, IIf(InStrRev(pack_no, ",") > 0, InStrRev(pack_no, ","), Len(pack_no))), 45)
                str3 = IIf(Len(str3) < 40, str3, Mid$(str3, 1, IIf(InStrRev(str3, ",") > 0, InStrRev(str3, ",") - 1, Len(str3))))
                str4 = Left(Mid$(pack_no, Len(str1) + 1 + Len(str2) + 1 + Len(str3) + 1, IIf(InStrRev(pack_no, ",") > 0, InStrRev(pack_no, ","), Len(pack_no))), 45)
                str4 = IIf(Len(str4) < 40, str4, Mid$(str4, 1, IIf(InStrRev(str4, ",") > 0, InStrRev(str4, ",") - 1, Len(str4))))
                str5 = Left(Mid$(pack_no, Len(str1) + 1 + Len(str2) + 1 + Len(str3) + 1 + Len(str4) + 1, IIf(InStrRev(pack_no, ",") > 0, InStrRev(pack_no, ","), Len(pack_no))), 45)
                str5 = IIf(Len(str5) < 40, str5, Mid$(str5, 1, IIf(InStrRev(str5, ",") > 0, InStrRev(str5, ",") - 1, Len(str5))))
                str6 = Left(Mid$(pack_no, Len(str1) + 1 + Len(str2) + 1 + Len(str3) + 1 + Len(str4) + 1 + Len(str5) + 1, IIf(InStrRev(pack_no, ",") > 0, InStrRev(pack_no, ","), Len(pack_no))), 45)
                str6 = IIf(Len(str6) < 40, str6, Mid$(str6, 1, IIf(InStrRev(str6, ",") > 0, InStrRev(str6, ",") - 1, Len(str6))))
                str7 = Left(Mid$(pack_no, Len(str1) + 1 + Len(str2) + 1 + Len(str3) + 1 + Len(str4) + 1 + Len(str5) + 1 + Len(str6) + 1, IIf(InStrRev(pack_no, ",") > 0, InStrRev(pack_no, ","), Len(pack_no))), 45)
                str7 = IIf(Len(str7) < 40, str7, Mid$(str7, 1, IIf(InStrRev(str7, ",") > 0, InStrRev(str7, ",") - 1, Len(str7))))
                str8 = Left(Mid$(pack_no, Len(str1) + 1 + Len(str2) + 1 + Len(str3) + 1 + Len(str4) + 1 + Len(str5) + 1 + Len(str6) + 1 + Len(str7) + 1, IIf(InStrRev(pack_no, ",") > 0, InStrRev(pack_no, ","), Len(pack_no))), 45)
                str8 = IIf(Len(str8) < 40, str8, Mid$(str8, 1, IIf(InStrRev(str8, ",") > 0, InStrRev(str8, ",") - 1, Len(str8))))
                str9 = Left(Mid$(pack_no, Len(str1) + 1 + Len(str2) + 1 + Len(str3) + 1 + Len(str4) + 1 + Len(str5) + 1 + Len(str6) + 1 + Len(str7) + 1 + Len(str8) + 1, IIf(InStrRev(pack_no, ",") > 0, InStrRev(pack_no, ","), Len(pack_no))), 45)
                str9 = IIf(Len(str9) < 40, str9, Mid$(str9, 1, IIf(InStrRev(str9, ",") > 0, InStrRev(str9, ",") - 1, Len(str9))))
                str10 = Left(Mid$(pack_no, Len(str1) + 1 + Len(str2) + 1 + Len(str3) + 1 + Len(str4) + 1 + Len(str5) + 1 + Len(str6) + 1 + Len(str7) + 1 + Len(str8) + 1 + Len(str9) + 1, IIf(InStrRev(pack_no, ",") > 0, InStrRev(pack_no, ","), Len(pack_no))), 45)
                str10 = IIf(Len(str10) < 40, str10, Mid$(str10, 1, IIf(InStrRev(str10, ",") > 0, InStrRev(str10, ",") - 1, Len(str10))))
                
                If Len(str1) + Len(str2) <= 45 Then
                    str1 = str1 & str2
                    str2 = ""
                End If
                If Len(str3) + Len(str4) <= 45 Then
                    str3 = str3 & str4
                    str4 = ""
                End If
                If Len(str5) + Len(str6) <= 45 Then
                    str5 = str5 & str6
                    str6 = ""
                End If
                If Len(str7) + Len(str8) <= 45 Then
                    str7 = str7 & str8
                    str8 = ""
                End If
                If Len(str9) + Len(str10) <= 45 Then
                    str9 = str9 & str10
                    str10 = ""
                End If
                
                ''aaa = Mid$(str1, 1, InStrRev(pack_no, ","))
                ccc = Mid$(pack_no1, 1, 45)
                ccc1 = Mid$(pack_no1, 46, 91)
                If str1 = "" Then
                 ' Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(str1)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(20) & Chr(179)
                Else
                    Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(str1)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(33) & Chr(179)
                    lineCnt = lineCnt + 1
                End If
                If str2 = "" Then
                  ' Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(str2)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(20) & Chr(179)
                Else
                   Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(str2)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(33) & Chr(179)
                   lineCnt = lineCnt + 1
                End If
                If str3 = "" Then
                  'Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(str3)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(20) & Chr(179)
                Else
                  Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(str3)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(33) & Chr(179)
                  lineCnt = lineCnt + 1
                End If
                If str4 = "" Then
                 ' Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(str4)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(20) & Chr(179)
                Else
                  Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(str4)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(33) & Chr(179)
                  lineCnt = lineCnt + 1
                End If
                If str5 <> "" Then
                  Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(str5)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(33) & Chr(179)
                  lineCnt = lineCnt + 1
                End If
                If str6 <> "" Then
                  Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(str6)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(33) & Chr(179)
                  lineCnt = lineCnt + 1
                End If
                If str7 <> "" Then
                    Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(str7)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(33) & Chr(179)
                    lineCnt = lineCnt + 1
                End If
                If str8 <> "" Then
                    Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(str8)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(33) & Chr(179)
                    lineCnt = lineCnt + 1
                End If
                If str9 <> "" Then
                    Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(str9)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(33) & Chr(179)
                    lineCnt = lineCnt + 1
                End If
                If str10 <> "" Then
                    Print #a, Space(2) & Chr(179) & Space(5) & Chr(179) & Padr(Trim(CStr(str10)), 44, " ") & Chr(179) & Space(11) & Chr(179) & Space(7) & Chr(179) & Space(16) & Chr(179) & Space(14) & Chr(179) & Space(17) & Chr(179) & Space(33) & Chr(179)
                    lineCnt = lineCnt + 1
                End If
            End If
             If Len(pack_no11) > 0 Then
               MsgBox "Unable to print all the Pack Nos.", vbOKOnly, "Kalsofte"
             End If
            
        
            
             If RS2("FREIGHT") > 0 Then
              'Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padl(" ", 11, " ") & Chr(179) & Padl("  ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(INF(rs2("freight"), 2) + "  ", 20, " ") & Chr(179)
             Else
             ' Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padl(" ", 11, " ") & Chr(179) & Padl(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
             End If
            'Else
              '  Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(INF(rs2("CHARITY"), 2) + "  ", 20, " ") & Chr(179)
            If RS2("FREIGHT") > 0 Then
               'Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr("", 33, " ") & Space(9) & Chr(179) & Padl(" ", 11, " ") & Chr(179) & Padl(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(INF(rs2("freight"), 2) + "  ", 20, " ") & Chr(179)
            Else
               'Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr("", 33, " ") & Space(9) & Chr(179) & Padl(" ", 11, " ") & Chr(179) & Padl(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
            End If
            End If
        'rs3.MoveNext
        'Loop
            Set rs5 = New Recordset
            'rs5.Open "select distinct a.product_code,b.description,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,a.aed_per,a.aed_amt,a.value,a.rate_ex,1 as rate_units,d.bo_type,d.bo_no,spack_no,epack_no from ig_invdt a,ig_product b,ig_bodt d,ig_bohd e where e.bo_type=d.bo_type and e.bo_no=d.bo_no and e.divcode=a.divcode and e.inv_no=a.inv_no and e.inv_type=a.inv_type and A.divcode=b.divcode AND A.PRODUCT_CODE=B.PRODUCT_CODE AND A.divcode=D.divcode AND A.PRODUCT_CODE=D.PRODUCT_CODE and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(u, 1, 2)) & "' and a.inv_no between '" & v & "' and '" & w & "'and a.divcode=b.divcode and a.product_code=b.product_code and a.product_code='" & rs3("product_code") & "' and a.inv_no='" & rs2("inv_no") & "'", cnn, adOpenStatic, adLockBatchOptimistic
            rs5.Open "select distinct a.product_code,b.description,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,a.aed_per,a.aed_amt,a.value,a.rate_ex,1 as rate_units,d.bo_type,d.bo_no from ig_invdt a,ig_product b,ig_bodt d,ig_bohd e where e.bo_type=d.bo_type and e.bo_no=d.bo_no and e.divcode=a.divcode and e.inv_no=a.inv_no and e.inv_type=a.inv_type and A.divcode=b.divcode AND A.PRODUCT_CODE=B.PRODUCT_CODE AND A.divcode=D.divcode AND A.PRODUCT_CODE=D.PRODUCT_CODE and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & V & "' and '" & W & "'and a.divcode=b.divcode and a.product_code=b.product_code and a.product_code='" & rs3("product_code") & "' and a.inv_no='" & RS2("inv_no") & "'", Cnn, adOpenStatic, adLockBatchOptimistic
        
                If RS2("INS") > 0 Then
                   ' Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr("  ", 12, " ") & Chr(179) & Padl(INF(rs2("INS"), 2) + "  ", 20, " ") & Chr(179)
                Else
                    'Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
                End If
             Sub_total = Sub_total + Val(RS2("freight")) + Val(RS2("CHARITY")) + Val(RS2("INS"))
             GRAND_TOTAL = GRAND_TOTAL + Val(RS2("freight")) + Val(RS2("CHARITY")) + Val(RS2("INS"))
             If Not rs5.EOF Then rs5.MoveNext
             'If Not rs5.EOF Then Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
             If Not rs5.EOF Then rs5.MoveNext
             If rs5.EOF = True Then
            '  Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr("", 12, " ") & Chr(179) & Padr("", 20, Chr(196)) & Chr(179)
            '  Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr("", 12, " ") & Chr(179) & Padl(INF(Sub_total, 2) + "  ", 20, " ") & Chr(179)
             ' Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr("", 12, " ") & Chr(179) & Padr(" ", 20, " ") & Chr(179)
'              If rs2("BED_AMT") > 0 Then
'                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(Format(Round(rs3("bed_amt"), 0), "#0.00"), 20, " ") & Chr(179)
'              Else
'                    If rs.RecordCount > 0 Then
'                        Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'                    Else
'                        Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'                    End If
'              End If
             Else
'                    If rs.RecordCount > 0 Then
'                        Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(Val(Format(Round(rs3("bed_amt"), 0), "#0.00")) + "  ", 20, " ") & Chr(179)
'                    Else
'                        Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(Format(Round(rs3("bed_amt"), 0), "#0.00") + "  ", 20, " ") & Chr(179)
'                    End If
                 End If
             Sub_total = Sub_total + Val(Round(rs3("bed_amt"), 0))
             GRAND_TOTAL = GRAND_TOTAL + Val(Round(rs3("bed_amt"), 0))
             If Not rs5.EOF Then rs5.MoveNext
'             If rs5.EOF = True Then
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'             Else
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'             End If
             If Not rs5.EOF Then rs5.MoveNext
'             If rs5.EOF = True Then
'                Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'             Else
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'             End If
             If Not rs5.EOF Then rs5.MoveNext
             If rs5.EOF = True Then
                 
'                If rs3("AED_AMT") > 0 Then
'                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(INF(Round(rs3("aed_amt"), 0), 2), 20, " ") & Chr(179)
'                Else
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'                End If
             Else
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr("AED(ST)", 12, " ") & Chr(179) & Padl(Val(Round(INF(rs3("aed_amt"), 2), 2)), 20, " ") & Chr(179)
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(INF(Round(rs3("aed_amt"), 2), 2), 20, " ") & Chr(179)
             End If
             Sub_total = Sub_total + Round(rs3("aed_amt"), 0)
             GRAND_TOTAL = GRAND_TOTAL + Round(rs3("aed_amt"), 0)
             If Not rs5.EOF Then rs5.MoveNext
             If rs5.EOF = True Then
'                If rs.RecordCount > 0 Then
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'                Else
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'                End If
             Else
'                If rs.RecordCount > 0 Then
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'                Else
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'                End If
             End If
             If Not rs5.EOF Then rs5.MoveNext
'             If rs5.EOF = True Then
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'             Else
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'             End If
             If Not rs5.EOF Then rs5.MoveNext
             If rs5.EOF = True Then
'                If rs2("CESS_AMT") > 0 Then
'                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(INF(rs2("cess_amt"), 2) + "  ", 20, " ") & Chr(179)
'                Else
'                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'                End If
             Else
                ' Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(INF(rs2("cess_amt"), 2) + "  ", 20, " ") & Chr(179)
             End If
            If Not rs5.EOF Then rs5.MoveNext
             If rs5.EOF = True Then
'                 If rs.RecordCount > 0 Then
'                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(Status, 20, " ") & Chr(179)
'                 Else
'                    Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(Status, 20, " ") & Chr(179)
'                 End If
             Else
'                If rs.RecordCount > 0 Then
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(CStr(rs!cess_per) + "%", 12, " ") & Chr(179) & Padl(Status, 20, " ") & Chr(179)
'                Else
'                 Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(Status, 20, " ") & Chr(179)
'                End If
             End If
'             Sub_total = Sub_total + Round(rs2("cess_amt"), 2)
'             GRAND_TOTAL = GRAND_TOTAL + Round(rs2("cess_amt"), 2)
'             Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr("", 20, Chr(196)) & Chr(179)
'             Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr("SUB TOTAL", 12, " ") & Chr(179) & Chr(27) & "E" & Padl(INF(Sub_total, 2) + "  ", 20, " ") & Chr(27) & "F" & Chr(179)
'             Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'             If rs2("TAX_AMT") > 0 Then
'                Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padl(INF(rs2("tax_amt"), 2) + "  ", 20, " ") & Chr(179)
'             Else
'                Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
'             End If
             GRAND_TOTAL = GRAND_TOTAL + Round(RS2("tax_amt"), 2)
             'End If
             'Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
            rs3.MoveNext
        Loop
        For I = lineCnt To 18
            Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(" ", 16, " ") & Chr(179) & Padr(" ", 14, " ") & Chr(179) & Padr(" ", 17, " ") & Chr(179) & Padr(" ", 33, " ") & Chr(179)
        Next
        Print #a, Space(2) & Chr(179) & Space(5) & Chr(195) & String(44, Chr(196)) & Chr(193) & String(11, Chr(196)) & Chr(193) & String(7, Chr(196)) & Chr(193) & String(2, Chr(196)) & String(14, Chr(196)) & Chr(193) & String(2, Chr(196)) & String(12, Chr(196)) & Chr(193) & String(2, Chr(196)) & String(15, Chr(196)) & Chr(195) & String(33, Chr(196)) & Chr(180)
        Print #a, Space(2) & Chr(179) & "     " & Chr(179) & Space(2) & Padr(Num_To_Word((INF(Round(GRAND_TOTAL, 0), 2))), 101, " ") & Padr("GRAND TOTAL", 12, " ") & Chr(27) & "E" & Padl((INF(Round(GRAND_TOTAL, 0), 2)) + "  ", 33, " ") & Chr(27) & "F" & Chr(179)
        Print #a, Space(2) & Chr(192) & String(5, Chr(196)) & Chr(193) & String(45, Chr(196)) & String(12, Chr(196)) & String(10, Chr(196)) & String(13, Chr(196)) & String(2, Chr(196)) & String(15, Chr(196)) & String(15, Chr(196)) & String(2, Chr(196)) & Chr(193) & String(33, Chr(196)) & Chr(217)
        Set rs4 = New Recordset
        rs4.Open "select slname,city,tinno,add1,add2,isnull(add3,'') as add3,city,pin,isnull(tngst,'') as tngst,isnull(ecc,' ') as ecc,isnull(cgst,'')as cgst,cgstdt from fa_slmas where slcode='" & RS2("cust_code") & "'", Cnn, adOpenStatic
        ''Print #a, Space(2) & String(143, Chr(196))
        If RS2!aed_amt + RS2!bed_amt > 0 Then
            Print #a, Space(2) & "TOTAL DUTY PAYABLE Rs." & Chr(27) & "E" & Padr(Format(RS2!aed_amt + RS2!bed_amt, "#.00"), 20, " ") & Chr(27) & "F" & Space(5) & "(In Words)" & Chr(27) & "E" & Num_To_Word(RS2!aed_amt + RS2!bed_amt) & Chr(27) & "F"
        Else
            Print #a, Space(2) & "TOTAL DUTY PAYABLE Rs."
        End If
        Print #a, Space(2) & String(156, Chr(196))
        Print #a, Space(2) & "S.No. and Date of Debit entry for duty in PLA/RG 23 A Part II/RG 23 C Part II" & Space(6) & "Name and address of the Consignee"
        Print #a, Space(2) & "............................................................................." & Space(6) & Chr(27) & "E" & rs4("slname") & Chr(27) & "F"
        Print #a, Space(2) & "Mode of Transport and Motor Vehicle Registration No. " & Chr(27) & "E" & Padr(RS2("vehicle_no"), 24, " ") & Chr(27) & "F" & Space(6) & Chr(27) & "E" & rs4("add1") & Chr(27) & "F"
        Print #a, Space(2) & "............................................................................." & Space(6) & Chr(27) & "E" & rs4("add2") & Chr(27) & "F" & Chr(27) & "E" & rs4("city") & Chr(27) & "F"
        Print #a, Space(2) & "Date and Time of issue of invoice." & Chr(27) & "E" & Padr(Format(RS2("date"), "dd/mm/yyyy"), 10, " ") & " @ " & Padr(CStr(RS2("pre_time")), 30, " ") & Space(6) & Padr(rs4("add3"), 30, " ") & Chr(27) & "F" & "ECC No : " & rs4("ecc")
        Print #a, Space(2) & "Date and Time of Removal of goods." & Chr(27) & "E" & Padr(Format(RS2("date"), "dd/mm/yyyy"), 10, " ") & " @ " & Padr(CStr(RS2("rem_time")), 30, " ") & Chr(27) & "F" & Space(7) & "TIN NO. :" & Chr(27) & "E" & Padr(rs4("tngst"), 19, " ") & Chr(27) & "F" & "CST NO.:" & Chr(27) & "E" & rs4("cgst") & " / " & (IIf(IsNull(rs4("cgstdt")) = True, " ", Format(rs4("cgstdt"), "dd-mm-yyyy"))) & Chr(27) & "F"
        Print #a, Space(2) & "Order No. " & Padr(RS2!ordrefno, 11, " ") & "Date " & Padr(RS2!ordrefno, 12, " ") & "Certified that the particulars given above are true and correct and the amount indicated represents the price actually"
        Print #a, Space(2) & "D.C. No.  ........... Date ..........." & "charged and that there is no flow additional consideration directly or indirectly  from  the buyer (or) Certified that "
        Print #a, Space(2) & "Documents thro ......................." & "the particulars  given above are true and coreect and the amount indicated is provisional as  additional consideration "
        Print #a, Space(2) & "                                      " & "will be received from the buyer on account of."
        Print #a, Space(2) & "                                      " & "                                                                      Signature of the Licence or his Authorised Agent"
        Print #a, Space(2) & "                                      " & "                                                                      For " & Chr(27) & "E" & Padr(rs1("divname"), 40, " ") & Chr(27) & "F"
        Print #a,
        Print #a,
        Print #a, Space(2) & Chr(27) & "E" & "    Prepared By                                      " & "         Checked By                                    AUTHORISED SIGNATORY" & Chr(27) & "F"
        GRAND_TOTAL = 0
        RS2.MoveNext
        Print #a,
        Print #a, Chr(12)
        Sno = 1
    Loop
    Close #a
'    a = FreeFile
'    Open "c:\notnot.bat" For Output As #a
'    Print #a, "cd\"
'    Print #a, "c:"
'    Print #a, "cd\"
'    Print #a, "type esi.txt>prn"
'    Close
'    RPTV.txtfile = "c:\esi.txt"
'    RPTV.Batfile = "c:\notnot.bat"
     a = FreeFile
     Call KALBATPROCESS("notnot")
er1:
    If Err.Number = 3021 Then
        MsgBox "Please enter the family details for this employee", vbInformation, head
        Close
    End If
    
End Sub

Public Sub Inv_PrePrintFormDirect(U As String, V As String, W As String, rh As String, ln As String, c As Integer, str As String, str1 As String)
On Error Resume Next
Dim va As Integer
Dim rs As New Recordset
Dim rs1 As Recordset
Dim RS2 As Recordset
Dim rs3 As Recordset
Dim rs4 As Recordset
Dim rs5 As Recordset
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
Dim per     As String
Dim k       As Integer
Dim ArrNo   As String
Dim ArrDt   As String
Dim CNo     As String
Dim CCNo    As String
Dim CDt     As String

per = Right(Trim(U), 2)
Set RS2 = New Recordset
RS2.Open "select a.inv_no,a.cr_days,a.pay_mode,a.cess_amt,a.pla_bed,a.pla_aed,a.delivery_dt,a.despatch_to,a.bo_no,isnull(a.freight,0) as freight,isnull(a.ins_amt,0) AS INS ,a.cex_inv_no,a.date,a.cust_code,a.matl_value,isnull(a.charity,0) AS CHARITY,a.bed_amt,a.aed_amt,a.educess_amt,a.tax_amt,a.lsc_amt,a.total_amt,b.slname,isnull(b.cgst,0) as cgst,b.cgstdt,b.add1,isnull(b.add2,'') as add2,isnull(b.add3,'') as add3,isnull(c.name,'')as  city, " & _
    "a.cons_add1,a.cons_add2,a.cons_add3,a.cons_add4,isnull(a.lr_no,'') as lr_no,a.lr_date,isnull(a.pre_time,' ') ptime,isnull(a.rem_time,' ') rtime,a.vehicle_no,a.pla_no,a.rg23a_no,a.rg23c_no,a.rnd_off,isnull(a.cess_per,0) cp,isnull(a.ins_per,0) ip,a.inv_type,a.vehicle_no,isnull(C.NAME,' ') despto,e.ordrefno,e.ordredate,d.name,RND_OFF,isnull(a.brok_code,'') brcode,n.BED_NOTIFY ,B.rc_no,A.PRE_TIME,A.REM_TIME,A.DELIVERY_DT,A.INS_AMT,e.orderno,e.orderdate,a.are_no,a.are_date " & _
    " from ig_invhd a,fa_slmas b,ig_area c,ig_area d ,ig_bohd e, ig_notify n where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & Trim(Mid(V, 1, 8)) & "' and '" & Trim(Mid(W, 1, 8)) & "' and a.cust_code=b.slcode and b.areacode *=d.area_code and a.despatch_to *=c.area_code and a.inv_no*=e.inv_no and a.inv_type*=e.inv_type and a.CEX_INV_TYPE *= n.NOTIFY_CODE order by a.inv_no", Cnn, adOpenStatic
    
If RS2.EOF = True Then
    MsgBox "No Records found for selected Invoice Number", vbInformation, head
    Exit Sub
End If

ArrNo = CStr(RS2("are_no"))
ArrDt = CStr(RS2("are_date"))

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
Set rs1 = New Recordset
rs1.Open "select divname,add1,add2,isnull(add3,'') as add3,city,rc_no,pincode,phone1,fax,isnull(tngst,'') as tngst,isnull(tngstdt,'') as tngstdt,isnull(cgst,'') as cgst,isnull(cgstdt,'') as cgstdt ,ce_code,range,range_addr1,range_addr2,range_addr3,division,isNull(division_addr1,'') as division_addr1,isNull(division_addr2,'') as division_addr2,isnull(division_addr3,'') as division_addr3,collectorate,pincode from pp_divmas where divcode='" & divcode & "'", Cnn, adOpenStatic

Do While Not RS2.EOF
    tot1 = 0
    tot2 = 0
    tot3 = 0
    
    Set rs4 = New Recordset
    rs4.Open "select slname,add1,add2,isnull(add3,'') as add3,city,pin,isnull(tngst,'') as tngst,isnull(tngstdt,'') as tngstdt, isnull(ecc,' ') as ecc,isnull(cgst,'')as cgst,isnull(cgstdt,'') as cgstdt,rc_no,phone1 from fa_slmas where slcode='" & RS2("cust_code") & "'", Cnn, adOpenStatic
    
    Set rs3 = New Recordset
    rs3.Open "select distinct a.product_code,b.description,a.cont_no,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,ISNULL(a.aed_per,0) AS aed_per,a.aed_amt,a.value,a.rate_ex,0 AS rate_units,a.tax_per,a.tax_amt,a.lsc_per,a.lsc_amt,isnull(b.bundle_wt,1) as bundle," & _
        "a.inv_type,E.DESCRIPTION AS NAME from ig_invdt a,ig_product b,ig_bodt d,IG_PRODUCTTYPE E where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "'  and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("inv_no") & "' AND E.PRODUCT_TYPE=B.PRODUCT_TYPE", Cnn, adOpenStatic, adLockBatchOptimistic

    Dim IR As Integer
    IR = 0
    Sno = 0
    
    Set rsc = New Recordset
    rsc.Open "select name,lr_no,isnull(b.rnd_off,0) as round ,isnull(total_amt,0) as total from ig_carrier a,ig_invhd b where a.carrier_code=b.carrier_code and b.inv_no='" & RS2("inv_no") & "'", Cnn
    Set RSNOT = New Recordset
    RSNOT.Open "select DISTINCT a.bed_notify,a.aed_notify,b.cone_wt,b.tariffhead,c.description type,c.bed_per,c.aed_per,c.cess_per,c.educess_per,d.lsc_per,d.tax_per,e.description from ig_notify a," & _
        "ig_product b,ig_producttype c,ig_invdt d ,ig_tax e where d.inv_no= '" & RS2(0) & "' and d.inv_type='" & RS2("inv_type") & "' and b.product_code = d.product_code and c.product_type = b.product_type and a.product_cat = c.product_cat and d.divcode = '" & divcode & "' and b.ltax_code*=e.tax_code and  d.divcode=b.divcode and b.divcode='" & divcode & "'", Cnn, adOpenStatic

    If Not rsc.EOF Then car = rsc(0)
    If k = 1 Then
        Print #a,
    End If
           
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a, Space(5) & CENTRE("(Under Rule 11(2) of Central Excise Rule 2002)", 80, " ")
    Print #a, Space(23) & Chr(14) & Mid$(U, 5, Len(U)) & Chr(18)
    Print #a,
    Print #a,
    Print #a, Space(10) & Space(43) & Space(0) & Chr(27) & Chr(87) & "1" & Padr(Format(Val(Right(RS2("inv_no"), 6)), "#0000"), 6, " ") & Chr(27) & Chr(87) & "0" & Space(0) & Chr(27) & Chr(87) & "1" & Padr(Format(RS2("Date"), "DD/MM/YY"), 10, " ") & Chr(27) & Chr(87) + "0"
    If rs3("inv_type") = "EX" Or rs3("inv_type") = "EE" Or rs3("inv_type") = "EM" Or rs3("inv_type") = "DX" Then
        Print #a, Space(10) & Chr(27) & "E" & Padr(rs4("slname"), 55, " ") & Chr(27) & "F"
    Else
        Print #a, Space(10) & Chr(27) & "E" & Padr(rs4("slname"), 45, " ") & Chr(27) & "F"
    End If

    Print #a, Space(10) & Padr(rs4("add1"), 45, " ") & Space(4) & Padr(RS2("orderno"), 10, " ") & Space(1) & Padr(Format(RS2("orderdate"), "dd/mm/yy"), 8, " ")
    If rs3("inv_type") = "EX" Or rs3("inv_type") = "EE" Or rs3("inv_type") = "EM" Or rs3("inv_type") = "DX" Then
        Print #a, Space(10) & Padr(rs4("add2"), 45, " ") & Space(5) & Padr(RS2("LR_no"), 10, " ") & Space(1) & Padr(Format(RS2("DELIVERY_DT"), "DD/MM/YY"), 8, " ")
    Else
        Print #a, Space(10) & Padr(rs4("add2"), 45, " ") & Space(5) & Padr(RS2("LR_no"), 10, " ") & Space(1) & Padr(Format(RS2("DELIVERY_DT"), "DD/MM/YY"), 8, " ")
    End If

    Print #a, Space(10) & Padr(RS2("city") & IIf(IsNull(rs4("pin")), " ", IIf(rs4("PIN") = "", " ", "-" & rs4("pin"))), 50, " ") & Space(0); Padr(RS2("VEHICLE_NO"), 12, " ")

    If rs4("PHONE1") = "" Then
        Print #a, Space(68) & Padr(RS2("DESPTO"), 25, " ")
    Else
        Print #a, Space(10) & "PH.NO :" & Padr(rs4("phone1"), 35, " ") & Space(8) & Padr(RS2("DESPTO"), 25, " ")
    End If

    crdate = RS2("cr_days")
    crdate1 = DateAdd("d", crdate, RS2("date"))
    Print #a, Space(10) & "R.C.No  :" & IIf(IsNull(RS2("rc_no")), Space(14), Padr(RS2("RC_NO"), 14, " ")) & Space(27) & Padr(Format(Val(Right(RS2("inv_no"), 6)), "#0000"), 8, " ") & Space(3) & Padr(Format(RS2("date"), "DD/MM/YY"), 8, " ")
    
    descrip = rs3("description")
    Set rs3 = New Recordset

    rs3.Open "select distinct a.product_code,b.description,sum(a.packs) as packs,sum(a.nett_kgs) as nett_kgs,sum(a.value) as value,sum(a.rate_ex)/count(a.rate_ex) as rate_ex,b.pack_type,(d.case_rate) as case_rate ,d.packchrg_wt,B.PRODUCT_TYPE  from ig_invdt a,ig_product b,ig_bodt d,IG_BOHD E where D.BO_NO=E.BO_NO AND D.BO_TYPE=E.BO_TYPE " & _
        "AND D.DIVCODE=E.DIVCODE AND A.DIVCODE=D.DIVCODE and a.invsno = d.sl_no AND a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("inv_no") & "' and a.inv_no=E.INV_no and a.inv_type=E.INV_type " & _
        "and a.product_code=d.product_code group by a.product_code,b.description,b.pack_type,d.packchrg_wt,case_rate,B.PRODUCT_TYPE ORDER BY A.product_code", Cnn, adOpenStatic
    
    Set rsb = New Recordset
    rsb.Open "select distinct a.product_code,b.description,sum(a.packs) as packs,sum(a.nett_kgs) as nett_kgs,sum(a.value) as value,sum(a.rate_ex)/count(*) as rate_ex,b.pack_type,sum(d.case_rate) as case_rate,a.invsno from ig_invdt a,ig_product b,ig_bodt d,IG_BOHD E where D.BO_NO=E.BO_NO AND D.BO_TYPE=E.BO_TYPE AND " & _
        " D.DIVCODE=E.DIVCODE AND A.DIVCODE=D.DIVCODE AND a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "'  and  a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("inv_no") & "' and a.inv_no=E.INV_no and a.inv_type=E.INV_type and a.product_code=d.product_code AND A.NETT_KGS=D.NETT_KGS  group by a.product_code,b.description,b.pack_type,d.packchrg_wt,a.invsno ORDER BY A.product_code,INVSNO", Cnn, adOpenStatic
    Do While Not rs3.EOF
        rate = Val(rs3!rate_ex)
        Sno = Sno + 1
        v1 = 0
        v1 = rs3("VALUE") + RS2("CHARITY")
        Print #a,
        Print #a, Space(22) & Padr(rs3("description"), 48, " ")
        Print #a,
        Print #a,
        Print #a,
        Print #a,
        Print #a, Space(10) & Padl(rs3("packs"), 4, " ") & Space(5) & Padl(INF(rs3("nett_kgs"), 3), 8, " ") & Space(4) & Padl(INF(rs3("rate_ex"), 2), 12, " ") & Space(2); Space(2 + 5) & Padl(INF(rs3("value"), 2), 14, " ") & Space(4) & Padl(INF(v1, 2), 14, " ")
        If RS2("CHARITY") > 0 Then
            'Print #a, Space(45) & "           Charity" & Space(7) & Padl(INF(rs2("CHARITY"), 2), 14, " ")
            Print #a, Space(45) & "Charity" & Space(4) & Padl(INF(RS2("CHARITY"), 2), 10, " ")
        Else
            Print #a,
        End If
        I = 48
        Set UOMRS = New Recordset
        UOMRS.Open "SELECT DESCRIPTION FROM IG_PACKTYPE WHERE PACK_TYPE='" & rs3!pack_type & "'", Cnn, adOpenStatic, adLockBatchOptimistic
        UOMRS.MoveFirst
            
        Set COMMODITY = New Recordset
        COMMODITY.Open "SELECT DESCRIPTION FROM IG_PRODUCTTYPE WHERE PRODUCT_TYPE='" & rs3("PRODUCT_TYPE") & "' ", Cnn, adOpenStatic
        COMMODITY.MoveFirst

        UNT = UOMRS("description")
        Set rs5 = New Recordset
        rs5.Open "select distinct a.product_code,b.description,l.description as ldesc,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,a.aed_per,a.aed_amt,a.value,a.rate_ex,1 as rate_units,d.bo_type,d.bo_no,spack_no,epack_no,packno_code,a.invsno from ig_invdt a,ig_product b,ig_bodt d,ig_bohd e,ig_lot l where l.lot_code = d.lot_code and e.bo_type=d.bo_type and e.bo_no=d.bo_no and e.divcode=a.divcode and" & _
            " e.inv_no=a.inv_no and e.inv_type=a.inv_type and A.divcode=b.divcode AND A.PRODUCT_CODE=B.PRODUCT_CODE AND A.divcode=D.divcode AND A.PRODUCT_CODE=D.PRODUCT_CODE AND A.CONT_TYPE=D.CONT_TYPE AND A.CONT_NO=D.CONT_NO and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & Trim(Mid(V, 1, 8)) & "' and '" & Trim(Mid(W, 1, 8)) & "'and a.divcode=b.divcode and " & _
            " a.product_code=b.product_code and a.product_code='" & rs3("product_code") & "' and a.invsno=d.sl_no" & _
            " and a.inv_no='" & RS2("inv_no") & "' and d.packchrg_wt=" & rs3("packchrg_wt") & " ", Cnn, adOpenStatic, adLockBatchOptimistic

        pack_no = " "
             
        tot1 = tot1 + rs3!value
        rs3.MoveNext
        ci = ci + 1
        rsb.MoveNext
    Loop
        
    t1 = 0
    If ci <= 3 Then 'starting if for 1 to 3 items edited on 08-09-2005
        If Sno = 1 Then
            Print #a,
            Print #a,
        End If
    Else
        If Sno = 4 Then
            Print #a,
            Print #a,
        End If
    
    End If 'Closing if for items ranging 1 to 3 on 08-09-2005
        
    If RSNOT.RecordCount > 0 Then
        'Print #a, Space(18) & Padr(COMMODITY("DESCRIPTION"), 20, " ") & Space(14) & IIf(IsNull(rsnot("bed_per")), "0.00", Padl(rsnot("bed_per"), 5, " ")) & "% on TAX  " & Space(3) & Padl(INF(rs2("bed_amt"), 2), 14, " ")
        Print #a, Space(18) & Padr(COMMODITY("DESCRIPTION"), 20, " ") & Space(5) & "CENVAT " & RSNOT("bed_per") & "% ON AV" & Space(12) & Padl(INF(RS2("bed_amt"), 2), 14, " ")
        Print #a, Space(18) & Padr(RSNOT("tariffhead"), 12, " ") & Space(13) & "EDU CESS "; RSNOT("educess_per") & "% ON CENVAT" & Space(6) & Padl(INF(RS2("educess_amt"), 2), 14, " ")
    Else
        Print #a, Space(18) & Padr(COMMODITY("DESCRIPTION"), 20, " ") & Space(14) & "CENVAT 8% ON AV" & Space(3) & Padl(INF(RS2("bed_amt"), 2), 14, " ")
        Print #a, Space(18) & Space(12) & Space(22) & Space(5) & "           " & Space(3) & Padl(INF(RS2("aed_amt"), 2), 14, " ")
    End If
    
    tot2 = Round(tot2 + RS2("bed_amt") + RS2("educess_amt"))
    Print #a,
        
    Set rs = New Recordset
    rs.Open "select distinct d.tax_per,d.lsc_per,c.vehicle_no AS VEHICLE,PRE_TIME,REM_TIME,a.PONO,a.PODATE," & _
            " a.bed_amt,a.aed_amt,a.cess_amt,a.educess_amt,a.tax_Amt,a.lsc_Amt,a.rnd_off,total_Amt,c.ordrefno," & _
            " c.ordredate,a.entdate,a.charity,A.REMARKS  from ig_invhd A,ig_bohd c,ig_invdt d where " & _
            " a.inv_no='" & RS2(0) & "' and a.date='" & Format(RS2("DATE"), "yyyy/mm/dd") & "' " & _
            " AND a.INV_TYPE='" & RS2("inv_type") & "' and a.inv_no=d.inv_no" & _
            " and a.inv_type=d.inv_type  and a.divcode=d.divcode  and" & _
            " a.DATE=c.DATE and a.divcode=c.divcode and a.bo_no=c.bo_no and a.inv_no=c.inv_no and a.cust_code=c.cust_code and a.divcode=d.divcode", Cnn, adOpenStatic
             
    X = Num_To_Word(Round(rs("total_amt"), 0))
    tot3 = tot1 + rs!bed_amt + rs!aed_amt + rs!cess_amt + rs!tax_Amt + rs!lsc_Amt + rs!rnd_off
    tot1 = tot1 + rs!bed_amt + rs!aed_amt + rs!cess_amt + rs!educess_amt + rs!Charity
    If RSNOT.RecordCount > 0 Then
        'Print #a, Space(10) & Padr(rsnot("BED_NOTIFY"), 40, " ") & Space(2) & IIf(rsnot("CESS_PER") > 0, Padl(rsnot("CESS_PER"), 5, " ") & "%          ", Space(5) & "           ") & Space(2) & Padl(INF(rs("cess_amt"), 2), 14, " ")
        Print #a, Space(10) & Padr(RSNOT("BED_NOTIFY"), 40, " ")
        Print #a, Space(10) & Padr(RSNOT("AED_NOTIFY"), 40, " ")
        Print #a, Space(70) & Padl(INF(tot1, 2), 14, " ")
        'CNo = CStr(rsnot("bed_notify"))
    Else
        Print #a, Space(10) & Space(40) & Space(2) & Space(5) & "%          " & Space(2) & Padl(INF(rs("cess_amt"), 2), 14, " ")
        Print #a, Space(10) & Space(40)
        Print #a, Space(70) & Padl(INF(tot1, 2), 14, " ")
    End If
             
    If rs("tax_amt") <> Empty And rs("tax_amt") <> "0" Then
        Print #a, Space(52) & Padl(rs("tax_per") & "%", 6, " ") & Space(6 + 6) & Padl(INF(rs("tax_amt"), 2), 14, " ")
    End If
    If RS2("tax_amt") = Empty Or RS2("tax_amt") = 0 Then
        Print #a, Space(50) & Padl("EXEMPTED  ", 10, " ")
    End If
         
    If rs("lsc_per") <> Empty And rs("lsc_per") <> "0" Then
        Print #a, Space(53) & Padl(rs("lsc_per") & "%", 5, " ") & Space(12) & Padl(INF(rs("lsc_Amt"), 2), 14, " ")
    Else
        Print #a, Space(85)
    End If

    Print #a, Space(85)
    Print #a, Space(70) & IIf(IsNull(RS2("FREIGHT")), " ", Padl(INF(RS2("FREIGHT"), 2), 14, " "))
    Print #a, Space(70) & IIf(IsNull(RS2("INS_AMT")), " ", Padl(INF(RS2("INS_AMT"), 2), 14, " "))
    Print #a, Space(85)
    Print #a, Space(70) & Padl(INF(rs("rnd_off"), 2), 14, " ")
    Print #a, Space(85)
    Print #a, Space(70) & Chr(27) + "E" & Padl(INF(rs("total_amt"), 2), 14, " ") & Chr(27) + "F"
    Print #a, Space(85)
    aa = "": B = 0:
    ' *** Total Invoice Value in Words and ***
    ' *** Triming more than one space      ***
    
    Print #a, Space(10) + Padr(Trim(Mid$(Num_To_Word(CStr(rs("total_amt"))), 8, Len(Num_To_Word(CStr(rs("total_amt")))))), 70, " ")
    Print #a,
    Print #a,
    If tot2 > 0 Then
        Print #a, Space(6) + "Rs " + Padr(INF(tot2, 2), 12, " ") + "(" + Padr(Trim(Mid$(Num_To_Word(CStr(tot2)), 8, Len(Num_To_Word(CStr(tot2))))), 61, " ") + ")"
    Else
        Print #a,
    End If
'    If rs("remarks") <> "" Or rs("remarks") <> Null Then
'        Print #a, Space(10) & Padr(rs("REMARKS"), 75, " ")
'    Else
'        Print #a,
'    End If
         
    'Print #a, Space(74)
                      
    If rs("tax_per") <> Empty And rs("tax_per") <> "0" Then

        ' *** Total AED & BED amt in Words ***
        X = IIf(rs!bed_amt + rs!aed_amt = 0, " ", Replace(Num_To_Word(Round(rs!bed_amt + rs!aed_amt, 0)), "  ", " "))
        X = Replace(X, "RUPEES ", "")
        If Len(X) > 40 Then
            If Mid(X, 40, 1) = " " Or Mid(X, 41, 1) = " " Then
                Print #a, Space(10) & Padr(Mid(X, 1, 40), 40, " ");
                Print #a, Padr(Mid(X, 41, Len(X)), 40, " ")
            Else
                aa = Right(X, 8)
                For j = 1 To 8
                    If Mid(aa, j, 1) = " " Then
                        Exit For
                    End If
                Next j
                B = 40 - 8 + (j - 1)
                Print #a, Space(10) & Padr(Mid(X, 1, B), 40, " ");
                Print #a, Padr(Mid(X, B + 1, Len(X)), 40, " ")
            End If
        ElseIf Len(X) > 0 Then
            Print #a, Space(10) & Padr(Mid(X, 1, Len(X)), 40, " ")
        End If
        If Len(X) = 0 Then
            Print #a, Space(10)
        End If
    Else
        X = rs("remarks")
        If Len(X) > 70 Then
            If Mid(X, 70, 1) = " " Or Mid(X, 71, 1) = " " Then
                Print #a, Space(10) & Padr(Mid(X, 1, 70), 70, " ")
                Print #a, Space(10) & Padr(Mid(X, 71, Len(X)), 70, " ")
            Else
                aa = Right(X, 8)
                For j = 1 To 8
                    If Mid(aa, j, 1) = " " Then
                        Exit For
                    End If
                Next j
                B = 80 - 8 + (j - 1)
                Print #a, Space(10) & Padr(Mid(X, 1, B), 70, " ")
                Print #a, Space(10) & Padr(Mid(X, B + 1, Len(X)), 70, " ")
            End If
        ElseIf Len(X) > 0 Then
            Print #a, Space(10) & Padr(Mid(X, 1, Len(X)), 70, " ")
        End If
        If Len(X) = 0 Then
            Print #a, Space(10)
        End If
    End If
    
    Set rsd = New Recordset
    rsd.Open "select distinct a.product_code,b.description,sum(a.packs) as packs,sum(a.nett_kgs) as nett_kgs,sum(a.value) as value,sum(a.rate_ex) as rate_ex,b.pack_type,(d.case_rate) as case_rate ,d.packchrg_wt from ig_invdt a,ig_product b,ig_bodt d,IG_BOHD E where D.BO_NO=E.BO_NO AND D.BO_TYPE=E.BO_TYPE " & _
            "AND D.DIVCODE=E.DIVCODE AND A.DIVCODE=D.DIVCODE AND a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("inv_no") & "' and a.inv_no=E.INV_no and a.inv_type=E.INV_type and a.product_code=d.product_code  group by a.product_code,b.description,b.pack_type,d.packchrg_wt,case_rate ORDER BY A.product_code", Cnn, adOpenStatic

    Do While Not rsd.EOF
        If rs5.State = adStateOpen Then rs5.Close
        Set rs5 = New Recordset
        rs5.Open "select distinct a.product_code,b.spack_no,b.epack_no,b.lot_code as ldesc  from ig_packnos a,ig_bodt b,IG_BOHD C where a.product_code=b.product_code and a.packno_code=b.packno_code" & _
                " and a.pack_type=b.pack_type and a.lot_code=b.lot_code and a.divcode=b.divcode AND C.BO_NO=B.BO_NO AND C.BO_TYPE=B.BO_TYPE AND C.DIVCODE=B.DIVCODE AND" & _
                "  a.pack_no>=spack_no and a.pack_no<=epack_no and  INV_no='" & RS2("inv_no") & "' and a.product_code='" & rsd("product_code") & "' AND B.BO_TYPE='" & Left(U, 2) & "'   order by b.lot_code", Cnn, adOpenStatic

        pack_no = " "
        rs5.MoveFirst
            
        lot_Des = ""
        lot_desc = ""
        GG = 1
            
        While Not rs5.EOF
            If pack_no = " " Then
                If rs5("spack_no") = rs5("epack_no") Then
                    pack_no = CStr(rs5("spack_no"))
                ElseIf rs5("spack_no") <> rs5("epack_no") Then
                    pack_no = CStr(rs5("spack_no")) & "-" & CStr(rs5("epack_no"))
                End If
            Else
                If CStr(rs5("spack_no")) = rs5("epack_no") Then
                    pack_no = pack_no & "," & CStr(rs5("spack_no"))
                ElseIf rs5("spack_no") <> rs5("epack_no") Then
                    pack_no = pack_no & "," & CStr(rs5("spack_no")) & "-" & CStr(rs5("epack_no"))
                End If
            End If
                
            If rs5("ldesc") <> lot_Des Then
                If GG = 1 Then
                    lot_desc = rs5("ldesc")
                Else
                    lot_desc = lot_desc + " , " + rs5("ldesc")
                End If
                lot_Des = rs5("ldesc")
            End If
            GG = GG + 1
            rs5.MoveNext
        Wend
                
        pack_no1 = Mid$(pack_no, 1, 20)
        pack_no2 = Mid$(pack_no, 21, 95)
        pack_no3 = Mid$(pack_no, 96, 170)
        pack_no4 = Mid$(pack_no, 171, 245)
        pack_no5 = Mid$(pack_no, 246, 325)
        tcnt = 0
        
        Print #a,
        Print #a, Space(5) & Padr(lot_desc, 20, " ");
        If str <> "" Then
            Print #a, Space(5) + Padr(str, 55, " ")
        Else
            Print #a,
        End If
        
        If Len(pack_no1) > 0 Then
            tcnt = tcnt + 1
            Print #a, Space(5) & Padr(Trim(CStr(pack_no1)), 20, " ");
        Else
            Print #a, Space(25);
        End If
        If str1 <> "" Then
            Print #a, Space(5) + Padr(str1, 55, " ")
        Else
            Print #a,
        End If

        If Len(pack_no2) > 0 Then
            tcnt = tcnt + 1
            Print #a, Space(5) & Padr(Trim(CStr(pack_no2)), 75, " ")
        End If
        If Len(pack_no3) > 0 Then
            tcnt = tcnt + 1
            Print #a, Space(5) & Padr(Trim(CStr(pack_no3)), 75, " ")
        End If
        If Len(pack_no4) > 0 Then
            tcnt = tcnt + 1
            Print #a, Space(5) & Padr(Trim(CStr(pack_no4)), 75, " ")
        End If
        If Len(pack_no5) > 0 Then
            tcnt = tcnt + 1
            Print #a, Space(5) & Padr(Trim(CStr(pack_no5)), 75, " ")
        End If
        rsd.MoveNext
    Loop
             
    If tcnt = 1 Then
        Print #a,
        Print #a,
        Print #a,
        Print #a,
    End If
    If tcnt = 2 Then
        Print #a,
        Print #a,
        Print #a,
    End If
    If tcnt = 3 Then
        Print #a,
        Print #a,
    End If
    If tcnt = 4 Then
        Print #a,
    End If
    
    Print #a,
    Print #a, Space(12) & Format(RS2("DATE"), "DD/MM/YY") & Space(4) & Format(RS2("DATE"), "DD/MM/YY")
    Print #a, Space(13) & Format(RS2("PRE_TIME"), "HH:MM") & Space(7) & Format(RS2("REM_TIME"), "HH:MM")
              
    RS2.MoveNext
    k = k + 1
    Print #a, Chr(12)
Loop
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
If Err.Number = 3021 Then
    MsgBox "Please enter the family details for this employee", vbInformation, head
    Close
End If

End Sub

Public Sub Inv_PrePrintFormNEWpro(U As String, V As String, W As String, rh As String, ln As String, c As Integer)
Dim rs As New Recordset
Dim rs1 As Recordset
Dim RS2 As Recordset
Dim rs3 As Recordset
Dim rs4 As Recordset
Dim rs5 As Recordset
Dim str As String
On Error GoTo Inv_PrePrintFormNEWpro_Error

Set Cnn = New Connection
Cnn.Open connectstring
Set RPTV = New Report.ReportView
Close
Close #a
a = FreeFile
'Open "C:\PPINV.TXT" For Output As #a
 Open KALFOLDERDATA & "\PPINV.TXT" For Output As #a
SR = CStr(pdate) + Space(2)
pg1 = 1
va = 1
Set RS2 = New Recordset
         
RS2.Open "select distinct a.inv_no,a.date,a.inv_type,a.cr_days,a.agent_code,a.brok_code,a.pay_mode,a.cess_amt,a.pla_bed,a.pla_aed,a.rg23a_bed,a.delivery_dt,a.despatch_to,a.bo_no,isnull(a.freight,0) as freight,isnull(a.ins_amt,0) AS INS ,a.cex_inv_no,a.date,a.cust_code,a.matl_value,isnull(a.charity,0) AS CHARITY,a.bed_amt,a.aed_amt,a.tax_amt,a.lsc_amt,a.total_amt,b.slname,isnull(b.cgst,0) as cgst,b.cgstdt,b.add1,isnull(b.add2,'') as add2,isnull(b.add3,'') as add3,isnull(c.name,'')as  city, " & _
         " a.rnd_off,a.educess_amt,a.cons_add1,a.cons_add2,a.cons_add3,a.cons_add4,isnull(a.lr_no,'') as lr_no,a.lr_date,isnull(a.pre_time,' ') ptime,isnull(a.rem_time,' ') rtime,a.vehicle_no,a.pla_no," & _
         " a.rg23a_no,a.rg23c_no,a.rnd_off,isnull(a.cess_per,0) cp,isnull(a.ins_per,0) ip,a.inv_type,a.vehicle_no,isnull(C.NAME,' ') despto,d.name,RND_OFF,isnull(a.brok_code,'') brcode,n.BED_NOTIFY as bed1,B.rc_no,A.PRE_TIME,A.REM_TIME,A.DELIVERY_DT,A.INS_AMT,f.name AS transportname,A.WAY_BILLNO,b.contphone,   " & _
         " a.way_billno,a.epcgno,t.name as countryname,a.otsno,a.container,a.form_are1,A.LR_NO,GROSSWT,PONO,COMINVNO,AGAINSTFORM  " & _
         " from ig_country t, ig_pinvhd a,fa_slmas b,ig_area c,ig_area d ,ig_bohd e, ig_notify n,ig_carrier f where  " & _
         " a.country_code *= t.country_code and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & Trim(Mid(V, 1, 8)) & "' and '" & Trim(Mid(W, 1, 8)) & "' and a.cust_code=b.slcode and b.areacode *=d.area_code and a.despatch_to *=c.area_code and  a.CEX_INV_TYPE *= n.NOTIFY_CODE and a.carrier_code *= f.carrier_code order by a.inv_no", Cnn, adOpenStatic
         
         'a.way_billno,a.epcgno,a.country_code,a.otsno,a.container,a.form_are1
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
Do While Not RS2.EOF
Set rsa = New Recordset
rsa.Open "select distinct a.product_code,b.description,a.cont_no,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,ISNULL(a.aed_per,0) AS aed_per,a.aed_amt,a.value,a.rate_ex,0 AS rate_units,a.tax_per,a.tax_amt,a.lsc_per,a.lsc_amt,isnull(b.bundle_wt,1) as bundle," & _
        "a.inv_type,E.DESCRIPTION AS NAME,b.product_type  from ig_pinvdt a,ig_product b,IG_PRODUCTTYPE E where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "'  and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("inv_no") & "' AND E.PRODUCT_TYPE=B.PRODUCT_TYPE", Cnn, adOpenStatic, adLockBatchOptimistic
    
Set RSS = New Recordset
RSS.Open "SELECT DESCRIPTION FROM IG_PRODUCTTYPE WHERE PRODUCT_TYPE='" & rsa("PRODUCT_TYPE") & "'", Cnn, adOpenStatic

Print #a,
Print #a,
Print #a,
Print #a,
Print #a,
Print #a,
Print #a,
'Print #a,
'Print #a, 'Space(22) + Chr(15) + Padr(IIf(IsNull(Rss("description")), " ", Rss("description")), 20, " ") + Chr(18)
'Print #a, 'Space(30) + Chr(14) + Chr(27) + "E" + "PROFORMA INVOICE" + Chr(27) + "F" + Chr(15)
'Print #a,
Set RSNOT = New Recordset
RSNOT.Open "select a.tax_per,a.bed_per,a.aed_per,a.lsc_per from ig_pinvdt a,ig_tax b where a.tax_code=b.tax_code and a.inv_no='" & RS2(0) & "' and a.inv_type='" & RS2("inv_type") & "' and a.divcode = '" & divcode & "'", Cnn, adOpenStatic
'rsnot.Open "select a.bed_notify,a.aed_notify,b.cone_wt,b.tariffhead,c.description type,c.bed_per,c.aed_per,c.cess_per,d.lsc_per,d.tax_per,e.description from ig_notify a," & _
           "ig_product b,ig_producttype c,ig_pinvdt d ,ig_tax e where d.inv_no= '" & rs2(0) & "' and d.inv_type='" & rs2("inv_type") & "' and b.product_code = d.product_code and c.product_type = b.product_type and a.product_cat = c.product_cat and d.divcode = '" & divcode & "' and b.ltax_code=e.tax_code and  d.divcode=b.divcode and b.divcode='" & divcode & "'", cnn, adOpenStatic
If RSNOT.RecordCount > 0 Then
    'Print #a, Space(22) + Chr(15) + Padr(IIf(IsNull(rsnot("tariffhead")), " ", rsnot("tariffhead")), 15, " ") + Space(15) + Chr(18)
Else
    'Print #a, Space(22) + Chr(15) + Padr(" ", 15, " ") + Chr(18)
End If
'Print #a, 'Space(30) + Chr(14) + Chr(27) + "E" + "PROFORMA INVOICE" + Chr(27) + "F" + Chr(15)
Set rs3 = New Recordset
rs3.Open "select slname,add1,add2,isnull(add3,'') as add3,city,pin,isnull(tngst,'') as tngst,isnull(tngstdt,'') as tngstdt, isnull(ecc,' ') as ecc,isnull(cgst,'')as cgst,isnull(cgstdt,'') as cgstdt,rc_no,phone1,tinno from fa_slmas where slcode='" & RS2("cust_code") & "'", Cnn, adOpenStatic
'broke
If IsNull(RS2("agent_code")) = False Then
    If IsNull(RS2("brok_code")) = False Then
        SLDES = " "
    Else
        Set rs4 = New Recordset
        rs4.Open "select slname from fa_slmas where slcode='" & RS2("agent_code") & "'", Cnn, adOpenStatic
        If rs4.RecordCount > 0 Then
            SLDES = rs4("slname")
        Else
            SLDES = " "
        End If
    End If
Else
    Set rs4 = New Recordset
    rs4.Open "select slname from fa_slmas where slcode='" & RS2("agent_code") & "'", Cnn, adOpenStatic
    If rs4.RecordCount > 0 Then
        SLDES = rs4("slname")
    Else
        SLDES = " "
    End If
 End If
 
Set Del = New Recordset
Del.Open "select name from ig_area where area_code = '" & RS2("despatch_to") & "' ", Cnn, adOpenStatic
Print #a, Space(30 - 1) + Chr(14) + Chr(27) + "E" + "PROFORMA INVOICE" + Chr(27) + "F" + Chr(18)
Print #a,
I = I + 1
Print #a,
Print #a,
'Print #a,
'Print #a, Space(8 + 6) + Chr(15) & Chr(27) & "E" + Padr(rs3("slname"), 48, " ") & Chr(27) & "F" + Space(60 + 2 - 15) + Space(2) + Chr(18) + Chr(14) + Chr(27) + "E" + Padr(Format(Val(Right(rs2("inv_no"), 6)), "#0000"), 8, " ") + Chr(27) + "F" + Chr(18)
'Print #a, Space(17) + Chr(14) + Chr(27) + "E" + Padr(CStr(Format(Val(Right(rs2("inv_no"), 6)), "#0000")), 6, " ") + Chr(27) + "F" + Chr(18) & Space(40) + Chr(14) + Chr(27) + "E" + Padr(CStr(Format(rs2("Date"), "DD/MM/YY")), 10, " ") + Chr(27) + "F" + Chr(18)
Print #a, Space(17) & Space(0) & Chr(27) & Chr(87) & "1" & Padr(Format(Val(Right(RS2("inv_no"), 6)), "#0000"), 6, " ") & Chr(27) & Chr(87) & "0" & Space(40) & Chr(27) & Chr(87) & "1" & Padr(Format(RS2("Date"), "DD/MM/YY"), 10, " ") & Chr(27) & Chr(87) + "0"
Print #a,
Print #a, Space(8) & Chr(27) & "E" & Padr(rs3("slname"), 45, " ") & Chr(27) & "F"
Print #a, Space(8) + Chr(18) + Chr(27) & "E" & Padr(rs3("add1"), 48, " ") & Chr(27) & "F" & Chr(18)
Print #a, Space(8) + Chr(18) + Chr(27) & "E" & Padr(rs3("add2"), 48, " ") & Chr(27) & "F" & Chr(18)
If IsNull(rs3("city")) And IsNull(rs3("pin")) Then
    Print #a, Space(8) + Chr(15) & Padr(" ", 48, " ") + Space(60 - 15) + Space(3) '+ Chr(18) + Padr(rs2!vehicle_no, 25, " ") + Chr(18)  ' Padr(rs2!Name, 25, " ") + Padr(rs2!Name, 25, " ") + Chr(18)
ElseIf Not IsNull(rs3("city")) And Not IsNull(rs3("pin")) Then
    Print #a, Space(8) + Chr(18) & Chr(27) & "E" & Padr(rs3("city") & IIf(IsNull(rs3("pin")), " ", IIf(rs3("PIN") = "", " ", "-" & rs3("pin"))), 48, " ") + Chr(27) & "F" + Space(60 - 15) + Space(2) '+ Chr(18) + Padr(rs2!vehicle_no, 25, " ") + Chr(18) ' Padr(rs2!Name, 25, " ")
Else
    Print #a, Space(8) + Chr(18) & Padr(rs3("pin"), 48, " ") + Space(60 - 15) + Space(3) ' + Chr(18) + Padr(rs2!vehicle_no, 25, " ") + Chr(18) ' Padr(rs2!Name, 25, " ")+ Padr(rs2!Name, 25, " ") + Chr(18)
End If
Print #a, Space(8) + Chr(15) + Space(6) + IIf(IsNull(rs3("tinno")), Space(48 - 6), "Tinno : " & Padr(rs3("tinno"), 42 - 8, " ")) + Space(62 - 15) + Space(4 + 2 + 3) + Chr(18) + Padr(RS2!vehicle_no, 25, " ") + Chr(18)
'Print #a, Space(8) + Chr(15) + Space(60 + 48 + 2 - 15) + Space(3) + Chr(18) + Chr(15) + Padr(rs2!transportname, 30, " ") + Chr(18)
'Print #a, Space(8) + Chr(15) + Space(60 + 48 + 2 - 15) + Space(3) + Chr(18) + Padr(rs2!lr_no, 25, " ")
'Print #a, Space(8) + Chr(15) + Space(60 + 48 + 2 - 15) + Space(3) + Chr(18) '+ Padr(rs2!WAY_BILLNO, 20, " ")
'Print #a, Space(8) + Chr(15) + Space(60 + 48 + 2 - 15) + Space(3) + Chr(18) + Padr(rs2!WAY_BILLNO, 20, " ") 'way bill no
'Print #a, Space(8) + Chr(15) + Space(60 + 48 + 2 - 15) + Space(3) + Chr(18) + Padr(rs2!AGAINSTform, 20, " ")  'Against Form
'Print #a,
''Print #a, Chr(15) + Space(60 - 15) + Space(3) + Chr(18) + Space(10) ' + "Contact No." 'Agent
'Print #a, Space(8) + Chr(15) + Space(60 + 48 - 15) + Space(3) + Chr(18) + Chr(15) + Padr(SLDES, 10, " ") + Chr(18) + Space(8) + Chr(15) + Padl(rs2!contphone, 15, " ") + Chr(18)
'Print #a, Space(8) + Chr(15) + Space(60 + 28 - 15) + Space(3) + Chr(18) + Chr(15) + ":" + Padr(SLDES, 30, " ") + Chr(18) + Space(8) + Chr(15) + Padl(rs2!contphone, 15, " ") + Chr(18)
Print #a,
Print #a,
Print #a,
If Del.RecordCount > 0 Then
    str = Del("name") 'Del("add1") + "," + IIf(IsNull(Del("add2")), "", Del("add2")) + "," + IIf(IsNull(Del("add3")), "", Del("add3") + ",") + IIf(IsNull(Del("city")), "", Del("city") + ",") + IIf(IsNull(Del("pin")), "", Del("pin")) + "," + Del("state")
End If
'Print #a, Space(15) + Chr(15) + Padr(str, 60, " ") + Chr(18)
'Print #a,
'Print #a,
'Print #a,
'Print #a,
I = I + 1
I = I + 10
tot1 = 0
'detail section
Set rs5 = New Recordset
'rs5.Open "select distinct a.product_code,b.description,sum(a.packs) as packs,sum(a.nett_kgs) as nett_kgs,sum(a.value) as value,avg(a.rate_ex) as rate1,d.lot_code,b.pack_type,(d.case_rate) as case_rate ,d.packchrg_wt,B.PRODUCT_TYPE,sum(b.blend) as blend  from ig_pinvdt a,ig_product b,ig_bodt d,IG_BOHD E where D.BO_NO=E.BO_NO AND D.BO_TYPE=E.BO_TYPE " & _
         "AND D.DIVCODE=E.DIVCODE AND A.DIVCODE=D.DIVCODE and a.invsno = d.sl_no AND a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & rs2("inv_no") & "' and a.inv_no=E.INV_no and a.inv_type=E.INV_type " & _
         "and a.product_code=d.product_code group by a.product_code,b.description,lot_code,b.pack_type,d.packchrg_wt,case_rate,B.PRODUCT_TYPE ORDER BY A.product_code", cnn, adOpenStatic
         
        'rs5.Open "select distinct a.product_code,b.description,sum(a.packs) as packs,sum(a.nett_kgs) as nett_kgs,sum(a.value) as value,avg(a.rate_ex) as rate1,b.pack_type,B.PRODUCT_TYPE,sum(b.blend) as blend  from ig_pinvdt a,ig_product b where  " & _
         " a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & rs2("inv_no") & "' " & _
         " group by a.product_code,b.description,b.pack_type,B.PRODUCT_TYPE ORDER BY A.product_code", cnn, adOpenStatic
                    
        rs5.Open "select distinct a.product_code,b.description,sum(a.packs) as packs,sum(a.nett_kgs) as nett_kgs,sum(a.value) as value,avg(a.rate_ex) as rate1,b.pack_type,B.PRODUCT_TYPE from ig_pinvdt a,ig_product b where  " & _
         " a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("inv_no") & "' " & _
         " group by a.product_code,b.description,b.pack_type,B.PRODUCT_TYPE ORDER BY A.product_code", Cnn, adOpenStatic
         
        kk = 0
        Do While Not rs5.EOF
        Set rsp = New Recordset
        rsp.Open "select distinct a.product_code,b.description,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,a.aed_per,a.aed_amt,a.value,a.rate_ex,1 as rate_units,a.invsno " & _
                 " from ig_pinvdt a,ig_product b where  A.divcode=b.divcode AND A.PRODUCT_CODE=B.PRODUCT_CODE AND  a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.divcode=b.divcode and " & _
                 " a.product_code=b.product_code and a.product_code='" & rs5("product_code") & "' " & _
                 " and a.inv_no='" & RS2("inv_no") & "' ", Cnn, adOpenStatic, adLockBatchOptimistic
             'rsp.Open "select distinct a.product_code,b.description,l.description as ldesc,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,a.aed_per,a.aed_amt,a.value,a.rate_ex,1 as rate_units,d.bo_type,d.bo_no,spack_no,epack_no,packno_code,a.invsno from ig_invdt a,ig_product b,ig_bodt d,ig_bohd e,ig_lot l where l.lot_code = d.lot_code and e.bo_type=d.bo_type and e.bo_no=d.bo_no and e.divcode=a.divcode and" & _
             " e.inv_no=a.inv_no and e.inv_type=a.inv_type and A.divcode=b.divcode AND A.PRODUCT_CODE=B.PRODUCT_CODE AND A.divcode=D.divcode AND A.PRODUCT_CODE=D.PRODUCT_CODE AND A.CONT_TYPE=D.CONT_TYPE AND A.CONT_NO=D.CONT_NO and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.divcode=b.divcode and " & _
             " a.product_code=b.product_code and a.product_code='" & rs5("product_code") & "' " & _
             " and a.inv_no='" & rs2("inv_no") & "' ", cnn, adOpenStatic, adLockBatchOptimistic

            'pack_no = " "
            rsp.MoveFirst
           ' lot_des = " "
            GG = 1
''''            While Not rsp.EOF
''''                If pack_no = " " Then
''''                    If rsp("spack_no") = rsp("epack_no") Then
''''                        pack_no = CStr(rsp("spack_no"))
''''                    ElseIf rsp("spack_no") <> rsp("epack_no") Then
''''                        pack_no = CStr(rsp("spack_no")) & "-" & CStr(rsp("epack_no"))
''''                    End If
''''                Else
''''                    If CStr(rsp("spack_no")) = rsp("epack_no") Then
''''                        pack_no = pack_no & "," & CStr(rsp("spack_no"))
''''                    ElseIf rsp("spack_no") <> rsp("epack_no") Then
''''                        pack_no = pack_no & "," & CStr(rsp("spack_no")) & "-" & CStr(rsp("epack_no"))
''''                    End If
''''                End If
''''                rsp.MoveNext
''''            Wend
'''
            'pkg = rs5("nett_kgs") / rs5("packs")
            'Print #a, Space(0) + CENTRE(pack_no, 15, " ") + Space(1) + CENTRE(INF(rs5("nett_kgs"), 3), 12, " "), Space(1) + Padl(INF(rs5("rate1"), 2), 10, " ") + Space(1) + Padl(INF(rs5("value"), 2), 17, " ") + Chr(18)
            Sno = Sno + 1
            'Print #a, Space(3) + Chr(18) + Padl(sno, 3, " ") + Space(2) + Chr(15) + Padr(rs5("description"), 40, " ") + Chr(18) + Space(2) + CENTRE(rs5("packs"), 7, " ") + Space(1) + CENTRE(INF(rs5("nett_kgs") / rs5("packs"), 3), 9, " ") + Space(1) + Padl(INF(rs5("nett_kgs"), 3), 8, " "), Space(0) + Padl(INF(rs5("rate1") * (rs5("nett_kgs") / rs5("packs")), 2), 9, " ") + Padl(INF(rs5("value"), 2), 13, " ") + Chr(18)
              'Print #a, Space(3) + Chr(18) + Padl(sno, 3, " ") + Space(2) + Chr(15) + Padr(rs5("description"), 40, " ") + Chr(18) + Space(2) + CENTRE(rs5("packs"), 7, " ") + Space(2) + CENTRE(INF(rs5("nett_kgs") / rs5("packs"), 3), 8, " ") + Space(2) + Padl(INF(rs5("nett_kgs"), 3), 10, " "), Space(0) + Padl(INF(rs5("rate1"), 2), 9, " ") + Padl(INF(rs5("value"), 2), 13, " ") + Chr(18)
            rate1 = IIf(Val(rs5("rate1")) = 0, 0, Val(rs5("rate1")))
            value = IIf(Val(rs5("value")) = 0, 0, Val(rs5("value")))
            Print #a, Space(4) & Chr(15) & Padr(rs5("description"), 65, " ") & Chr(18) & Space(2) & Padl(rs5("packs"), 4, " ") & Space(4) & Padl(INF(rs5("nett_kgs"), 3), 8, " ") & Space(3) & Padl(Format(rate1, "#0.00"), 8, " ") & Space(2) & Padl(Format(value, "#0.00"), 14, " ")
            I = I + 1
            kk = kk + 1
            tot1 = tot1 + value
        rs5.MoveNext
        Loop
        'a.epcgno,a.country_code,a.otsno,a.container,a.form_are1
Print #a,
'Print #a, Space(9) + Chr(15) + "EPCG No.            : "; Padr(rs2!epcgno, 50, " ") + Chr(18)
'Print #a, Space(9) + Chr(15) + "Country Of Dest.    : "; Padr(rs2!countryname, 20, " ") + Chr(18)
'Print #a, Space(9) + Chr(15) + "OTS No.             : "; Padr(rs2!otsno, 20, " ") + Chr(18)
'Print #a, Space(9) + Chr(15) + "Container No.       : "; Padr(rs2!Container, 20, " ") + Chr(18)
'Print #a, Space(9) + Chr(15) + "Form Are - 1 No.    : "; Padr(rs2!form_are1, 20, " ") + Chr(18)
'Print #a, Space(9) + Chr(15) + "Commerical Inv No.  : "; Padr(rs2!Cominvno, 20, " ") + Chr(18)
'Print #a, Space(9) + Chr(15) + "PO No.              : "; Padr(rs2!pono, 20, " ") + Chr(18)
'Print #a, Space(9) + Chr(15) + "Gross Weight        : "; Padr(rs2!grosswt, 20, " ") + Chr(18)
   'kk = kk + 9
    For KI = 1 To 5 - kk
        Print #a,
    Next
'    wk = IIf(IsNull(rs2("bed_amt")), 0, rs2("bed_amt")) + IIf(IsNull(rs2("educess_amt")), 0, rs2("educess_amt"))
'    If wk > 0 Then
'        Y = Num_To_Word(Round(wk, 0))
'    Else
'        Y = "Nil Only"
'    End If
'Print #a,
''Print #a,
'Print #a,
''Print #a, Space(6) + Padl(" ", 6, " ") + Space(1) + Padr(" ", 35, " ") + Padl(" ", 15, " ") + Space(2) + Padr(" ", 15, " ") + Chr(18) + Space(1) + Padl(INF(" ", 3), 14, " ") + Padl(INF(" ", 3), 12, " "), Space(1) + Padl(INF(" ", 2), 7, " ") + Space(1) + Chr(18) + Padl(INF(tot1, 2), 18, " ") + Chr(18)
'Print #a, Space(3) + Chr(18) + Padl(" ", 3, " ") + Space(2) + Chr(15) + Padr(" ", 40, " ") + Chr(18) + Space(2) + CENTRE(" ", 7, " ") + Space(2) + CENTRE(" ", 8, " ") + Space(2) + Padl(" ", 10, " "), Space(0) + Padl(" ", 9, " ") + Padl(INF(tot1, 2), 13, " ") + Chr(18)
'Print #a,
'If rsnot.RecordCount > 0 Then
'    'Print #a, Space(6) + Chr(15) + Padl(" ", 6, " ") + Space(1) + Padr(" ", 35, " ") + Padl(" ", 15, " ") + Space(2) + Padr(" ", 15, " ") + Space(1) + Padl(INF(" ", 3), 14, " ") + Padl(INF(" ", 3), 3, " ") + Chr(18) + IIf(rsnot!tax_per > 0, Padl(INF(rsnot!tax_per, 2), 6, " "), Space(6)) + Chr(15) + Space(1) + Padl(INF(" ", 2), 7, " ") + Space(1) + Chr(18) + Padl(INF(rs2("TAX_amt"), 2), 18, " ") + Chr(18)
'    Print #a, Space(3) + Chr(18) + Padl(" ", 3, " ") + Space(2) + Chr(15) + Padr(" ", 40, " ") + Chr(18) + Space(2) + CENTRE(" ", 7, " ") + Space(2) + CENTRE(" ", 8, " ") + Space(2) + IIf(rsnot!tax_per > 0, Padl(INF(rsnot!tax_per, 2), 19, " "), Space(19)) & Space(4) + Padl(INF(rs2("TAX_amt"), 2), 13, " ") + Chr(18)
'Else
'    'Print #a, Space(6) + Chr(15) + Padl(" ", 6, " ") + Space(1) + Padr(" ", 35, " ") + Padl(" ", 15, " ") + Space(2) + Padr(" ", 15, " ") + Space(1) + Padl(INF(" ", 3), 14, " ") + Padl(INF(" ", 3), 3, " ") + Chr(18) + Padl(" ", 6, " ") + Chr(15) + Space(1) + Padl(INF(" ", 2), 7, " ") + Space(1) + Chr(18) + Padl(INF(rs2("TAX_amt"), 2), 18, " ") + Chr(18)
'    Print #a, Space(3) + Chr(18) + Padl(" ", 3, " ") + Space(2) + Chr(15) + Padr(" ", 40, " ") + Chr(18) + Space(2) + CENTRE(" ", 7, " ") + Space(2) + CENTRE(" ", 8, " ") + Space(2) + Padl(" ", 10, " "), Space(0) + Padl(" ", 9, " ") + Padl(INF(rs2("TAX_amt"), 2), 13, " ") + Chr(18)
'End If
'Print #a,
''Print #a, Space(6) + Chr(15) + Padl(" ", 6, " ") + Space(1) + Padr(" ", 35, " ") + Padl(" ", 15, " ") + Space(2) + Padr(" ", 15, " ") + Space(1) + Padl(INF(" ", 3), 14, " ") + Padl(INF(" ", 3), 12, " "), Space(1) + Padl(INF(" ", 2), 7, " ") + Space(1) + Chr(18) + Padl(INF(rs2("Cess_amt"), 2), 16, " ") + Chr(18)
'Print #a, Space(3) + Chr(18) + Padl(" ", 3, " ") + Space(2) + Chr(15) + Padr(" ", 40, " ") + Chr(18) + Space(2) + CENTRE(" ", 7, " ") + Space(2) + CENTRE(" ", 8, " ") + Space(2) + Padl(" ", 10, " "), Space(0) + Padl(" ", 9, " ") + Padl(INF(rs2("Cess_amt"), 2), 13, " ") + Chr(18)
''Print #a,
''Print #a, Space(6) + Chr(15) + Padl(" ", 6, " ") + Space(1) + Padr(" ", 35, " ") + Padl(" ", 15, " ") + Space(2) + Padr(" ", 15, " ") + Space(1) + Padl(INF(" ", 3), 14, " ") + Padl(INF(" ", 3), 12, " "), Space(1) + Padl(INF(" ", 2), 7, " ") + Space(1) + Chr(18) + Padl(INF(rs2("charity"), 2), 16, " ")  '+ Chr(18)
'Print #a, Space(3) + Chr(18) + Padl(" ", 3, " ") + Space(2) + Chr(15) + Padr(" ", 40, " ") + Chr(18) + Space(2) + CENTRE(" ", 7, " ") + Space(2) + CENTRE(" ", 8, " ") + Space(2) + Padl(" ", 10, " "), Space(0) + Padl(" ", 9, " ") + Padl(INF(rs2("charity"), 2), 13, " ") + Chr(18)
''Print #a, Space(6) + Chr(15) + Padl(" ", 6, " ") + Space(1) + Padr(" ", 35, " ") + Padl(" ", 15, " ") + Space(2) + Padr(" ", 15, " ") + Space(1) + Padl(INF(" ", 3), 14, " ") + Padl(INF(" ", 3), 12, " "), Space(1) + Padl(INF(" ", 2), 7, " ") + Space(1) + Chr(18) + Padl(IIf(rs2("rnd_off") > 0, INF(rs2("rnd_off"), 2), Format(rs2("rnd_off"), "#0.00")), 16, " ") + Chr(18)
''Print #a, Space(3) + Chr(18) + Padl(" ", 3, " ") + Space(2) + Chr(15) + Padr(" ", 40, " ") + Chr(18) + Space(2) + CENTRE(" ", 7, " ") + Space(2) + CENTRE(" ", 8, " ") + Space(2) + Padl(" ", 10, " "), Space(0) + Padl(" ", 9, " ") + Padl(IIf(rs2("rnd_off") > 0, INF(rs2("rnd_off"), 2), Format(rs2("rnd_off"), "#0.00")), 13, " ") + Chr(18)
'
'Print #a, Space(3) + Chr(18) + Padl(" ", 3, " ") + Space(2) + Chr(15) + Padr(" ", 40, " ") + Chr(18) + Space(2) + CENTRE(" ", 7, " ") + Space(2) + CENTRE(" ", 8, " ") + Space(2) + Padl(" ", 10, " "), Space(0) + Padl(" ", 9, " ") + Padl(IIf(rs2("rnd_off") > 0, Format(rs2("rnd_off"), "#0.00"), Format(rs2("rnd_off"), "#0.00")), 13, " ") + Chr(18)
'
'Print #a,
''Print #a, Space(6) + Chr(15) + Padl(" ", 6, " ") + Space(1) + Padr(" ", 35, " ") + Padl(" ", 15, " ") + Space(2) + Padr(" ", 15, " ") + Space(1) + Padl(INF(" ", 3), 14, " ") + Padl(INF(" ", 3), 12, " "), Space(1) + Padl(INF(" ", 2), 7, " ") + Space(1) + Chr(18) + Chr(27) + "E" + Padl(INF(rs2("total_amt"), 2), 16, " ") + Chr(27) + "F" '+ Chr(18)
'Print #a, Space(3) + Chr(18) + Padl(" ", 3, " ") + Space(2) + Chr(15) + Padr(" ", 40, " ") + Chr(18) + Space(2) + CENTRE(" ", 7, " ") + Space(2) + CENTRE(" ", 8, " ") + Space(2) + Padl(" ", 10, " "), Space(0) + Padl(" ", 9, " ") + Padl(INF(rs2("total_amt"), 2), 13, " ") + Chr(18)
'Print #a,
''Print #a,

X = Num_To_Word(Round(RS2("total_amt"), 0))
'X = Replace(X, "RUPEES ", " ")
'                 If Len(X) > 70 Then
'                    If Mid(X, 70, 1) = " " Or Mid(X, 71, 1) = " " Then
'                        Print #a, Chr(27) + "E" + Chr(15) + Space(10 + 4) & Padr(Mid(X, 1, 70), 70, " "); Chr(18) + Chr(27) + "F";
'                        Print #a, Chr(27) + "E" + Chr(15) + Padr(Mid(X, 71, Len(X)), 70, " ") + Chr(18) + Chr(27) + "F"
'                    Else
'                        aa = Right(X, 8)
'                        For j = 1 To 8
'                            If Mid(aa, j, 1) = " " Then
'                                Exit For
'                            End If
'                        Next j
'                        B = 50 - 8 + (j - 1)
'                        'Print #a, Space(6) & Padr(Mid(x, 1, B), 40, " ") & Space(18) & Padl(INF(rs("total_amt"), 2), 12, " ")
'                        Print #a, Chr(27) + "E" + Chr(15) + Space(10 + 4) & Padr(Mid(X, 1, B), 70, " "); Chr(18) + Chr(27) + "F";
'                        Print #a, Chr(27) + "E" + Chr(15) + Padr(Mid(X, B + 1, Len(X)), 70, " ") + Chr(18) + Chr(27) + "F"
'                    End If
'                ElseIf Len(X) > 0 Then
'                        'Print #a, Space(6) & Padr(Mid(x, 1, Len(x)), 40, " ") & Space(18) & Padl(INF(rs("total_amt"), 2), 12, " ")
'                        Print #a, Chr(27) + "E" + Chr(15) + Space(10 + 4) & Padr(Mid(X, 1, Len(X)), 70, " "); Chr(18) + Chr(27) + "F"
'                End If
'                If Len(X) = 0 Then
'                        Print #a, Chr(27) + "E" + Chr(15) + Space(10 + 4) & "Nil" + Chr(18) + Chr(27) + "F" + Chr(18)
'                End If
'             Print #a,
'
'             Print #a,
'             If rs2("cr_days") > 0 Then
'                date1 = DateAdd("d", rs2("cr_days"), Date)
'                            Print #a, Space(20) + Chr(15) + Padr(Format(date1, "dd/mm/yy"), 10, " ") + Chr(18)
'             Else
'                            Print #a, Space(20) + Chr(15) + Padr(" ", 10, " ") + Chr(18)
'             End If

    If Not RSNOT.EOF Then Bed = IIf(IsNull(RSNOT("bed_per") Or RSNOT("bed_per") = 0), Padl("", 19, " "), Padl(RSNOT("bed_per"), 5, " ")) & Padl(INF(RS2("bed_amt"), 2), 14, " ")
    'Print #a,
    Print #a, Space(73) & Padl(Format(tot1, "#0.00"), 14, " ")
    Print #a,
    'Print #a, Space(8) & Padr(Trim(CStr(pack_no1)), 33, " ") & Space(15) & IIf(IsNull(rsnot("bed_per") Or rsnot("bed_per") = 0), Padl("", 19, " "), Padl(rsnot("bed_per"), 5, " ")) & Padl(INF(rs2("bed_amt"), 2), 14, " ")
    Print #a, Space(3 + 40) & Space(17) & IIf(Bed = 0, " ", Bed)
    Print #a, 'Space(3) & Padr(Trim(CStr(pack_no2)), 40, " ")
    Print #a, Space(3) & Padr("", 35, " ") & Space(22) & IIf(IsNull(RS2("aed_amt")), " ", Padl(INF(RS2("aed_amt"), 2), 14, " "))
    
    
    totd = RS2!bed_amt + RS2!aed_amt '+ rs2!cess_amt
    Print #a,
    Print #a, Space(10) & IIf(totd > 0, Padl(INF(totd, 2), 14, " "), Padl("", 14, " ")) & Space(37) & IIf(RS2("CP") > 0, Padl(RS2("CP"), 5, " ") & " ", Space(5) & "    ") & Space(6) & Padl(INF(RS2("cess_amt"), 2), 14, " ")
    
    'If RSNOT.RecordCount > 0 Then
'        Print #a, Space(10) & Padr(rsnot("BED_NOTIFY"), 40, " ") & Space(2) & IIf(rsnot("CESS_PER") > 0, Padl(rsnot("CESS_PER"), 5, " ") & "%          ", Space(5) & "           ") & Space(2) & Padl(INF(rs("cess_amt"), 2), 14, " ")
'        Print #a, Space(10) & Padr(rsnot("AED_NOTIFY"), 40, " ")
'        Print #a, Space(70) & Padl(INF(tot1, 2), 14, " ")\
                  
          
          'Print #a,
          'Print #a, Space(70) & Padl(INF(tot1, 2), 14, " ")
    'Else
        'Print #a, Space(10) & Space(40) & Space(2) & Space(5) & "%          " & Space(2) & Padl(INF(rs("cess_amt"), 2), 14, " ")
        'Print #a, Space(10) & Space(40)
        'Print #a, Space(70) & Padl(INF(tot1, 2), 14, " ")
        'Print #a, Space(10) & IIf(totd > 0, Padl(INF(totd, 2), 14, " "), Padl("", 14, " "))
    'End If
     
    'Print #a,
    Print #a,
    If RS2("tax_amt") <> Empty And RS2("tax_amt") <> "0" Then
        'Print #a, Space(10) & IIf(rs("tax_amt") > 0, Padl(INF(rs("tax_amt"), 2), 14, " "), Padl("", 14, " ")) & Space(25)
        Print #a, Space(62) & Padl(RS2("tax_per") & "", 3, " ") & Space(8) & Padl(INF(RS2("tax_amt"), 2), 14, " ")
    End If

    'Print #a,
    If RS2("rnd_off") = 0 Then
        Print #a,
    Else
        Print #a, Space(73) & Padl(Format(RS2("rnd_off"), "0.00"), 14, " ")
    End If
    Print #a, Space(85)
    total_amt = IIf(Val(RS2("total_amt")) = 0, 0, Val(RS2("total_amt")))
    Print #a, Space(73) & Chr(27) + "E" & Padl(Format(total_amt, "#0.00"), 14, " ") & Chr(27) + "F"
    Print #a, Space(85)
    aa = "": B = 0:
    ' *** Total Invoice Value in Words and ***
    ' *** Triming more than one space      ***
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    'Print #a,
    'Print #a,
    Print #a, Space(22) + IIf(totd > 0, Padr(Trim(Mid$(Num_To_Word(CStr(totd)), 8, Len(Num_To_Word(CStr(totd))))), 65, " "), "")
    Print #a,
    Print #a, Space(22) + Padr(Trim(Mid$(Num_To_Word(CStr(RS2("total_amt"))), 8, Len(Num_To_Word(CStr(RS2("total_amt")))))), 65, " ")
    Print #a, Chr(18)
 
    Print #a, Space(66) & Format(RS2("REM_TIME"), "HH:MM")
    Print #a,
    Print #a,
    Print #a, Space(66) & Format(RS2("PRE_TIME"), "HH:MM") '& Space(7) & Format(rs2("REM_TIME"), "HH:MM")
    Print #a,
    Print #a, Space(12) & Format(RS2("DATE"), "DD/MM/YY") '& Space(4) & Format(rs2("DATE"), "DD/MM/YY")
    'Print #a, Space(12) & rs1("City")
    RS2.MoveNext
    

Print #a, Chr(12)
Loop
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
    If Err.Number = 3021 Then
        MsgBox "Please enter the family details for this employee", vbInformation, head
        Close
    End If

Exit Sub
Inv_PrePrintFormNEWpro_Error:
    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Inv_PrePrintFormNEWpro of Module Inv_Preprint", vbInformation, head
    Screen.MousePointer = 0

End Sub

