Attribute VB_Name = "Inv_PreprintingSrtl"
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
Public Sub Inv_PrePrintSRTL(U As String, m As String)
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
 RS2.Open "select distinct(a.invono),a.inv_type,a.party_code,a.credit_day,a.pay_mode,a.cess_amt,a.edu_cessamt,a.hs_cessamt,a.bed_amt,a.aed_amt,a.despatch_to,a.invdt,a.matl_value,a.itamt,a.it_amt,a.sc_Amt,a.itscamt,a.totalamt,a.tax,b.slname,isnull(b.cgst,0) as cgst,b.cgstdt,b.add1,isnull(b.add2,'') as add2,isnull(b.add3,'') as add3,isnull(c.name,'')as  city, " & _
          "a.bags_det,a.cons_add1,a.cons_add2,a.cons_add3,a.cons_add4,isnull(a.lr_number,'') as lr_Number,a.lrdate,isnull(a.prep_time,' ') ptime,isnull(a.rem_time,' ') rtime,a.vehicleno,a.roundoff,a.inv_type,isnull(C.NAME,' ') despto,d.name,n.BED_NOTIFY ,B.rc_no,A.PREp_TIME,A.REM_TIME,G.NAME AS CARR_NAME, " & _
          "N.bed_notify,N.aed_notify " & _
          "from ig_winvhd a,fa_slmas b,ig_area c,ig_area d , ig_notify n,IG_CARRIER G where a.divcode='" & divcode & "' and a.invoNo='" & U & "' AND a.party_code=b.slcode and b.areacode *=d.area_code and a.despatch_to *=c.area_code  and a.CEX_INV_TYPE *= n.NOTIFY_CODE AND G.CARRIER_CODE=A.CARR_CODE order by a.invono", Cnn, adOpenStatic
       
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
Do While Not RS2.EOF
    tot1 = 0
    tot2 = 0
    tot3 = 0
    
    Set rs4 = New Recordset
    rs4.Open "select slname,add1,add2,isnull(add3,'') as add3,city,pin,isnull(tngst,'') as tngst,isnull(tngstdt,'') as tngstdt, isnull(ecc,' ') as ecc,isnull(cgst,'')as cgst,isnull(cgstdt,'') as cgstdt,rc_no,phone1,TINNO,isnull(pan,'') as pan from fa_slmas where slcode='" & RS2("party_code") & "'", Cnn, adOpenStatic
          
    Dim IR As Integer
    IR = 0
    Sno = 0
    
    If Not rsc.EOF Then car = rsc(0)
    If k <> 1 Then
        Print #a,
    End If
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
    If VAgentAbbr <> "" Then
        Print #a, Space(60) & VAgentAbbr
    Else
        Print #a,
    End If
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a, Space(15) & Space(0) & Chr(27) & Chr(87) & "1" & Padr(Format(Val(Right(RS2("invono"), 6)), "#0000"), 6, " ") & Chr(27) & Chr(87) & "0" & Space(44) & Chr(27) & Chr(87) & "1" & Padr(Format(RS2("invdt"), "DD/MM/YY"), 10, " ") & Chr(27) & Chr(87) + "0"
    
    Dim vDeliAtHead As String
    Dim vDeli1 As String
    Dim vDeli2 As String
    Dim vDeli3 As String
    Dim vDeli4 As String
    Print #a,
    Print #a, Space(10) & Chr(27) & "E" & Padr(rs4("slname"), 45, " ") & Chr(27) & "F"
    Print #a, Space(10) & Padr(rs4("add1"), 40, " ") & Space(5) & "PAN NO :" & Padr(rs4("PAN"), 25, " ")
    Print #a, Space(10) & Padr(rs4("add2"), 40, " ") & Space(5) & Padr(" ", 25, " ") '& Padr(rs2("LR_number"), 10, " ") & Space(1) & Padr(" ", 8, " ")
    Print #a, Space(10) & Padr(RS2("city") & IIf(IsNull(rs4("pin")), " ", IIf(rs4("PIN") = "", " ", "-" & rs4("pin"))), 30, " ") & Space(10) & Padr(" ", 20, " ") 'Padr(rs2("VEHICLENO"), 12, " ")
    If IIf(IsNull(rs4("PHONE1")), "", rs4("PHONE1")) <> "" Then
        Print #a, Space(10) & Padr(IIf(IsNull(rs4("phone1")), " ", rs4("phone1")), 35, " ") & Space(5) & Padr(" ", 25, " ") '& Space(8) & Padr(rs2("DESPTO"), 25, " ")
    End If
    '-----  Address for prasad
    
    Dim DRs As Recordset
    Set DRs = New Recordset
    DRs.Open "Select ISNULL(name,'') as name from IG_area where area_code='" & RS2("despatch_to") & "'", Cnn, adOpenStatic
        
    If Not (IsNull(rs4("TINNO") & " ")) Then
        Print #a, Space(10) & "TIN NO:" & Padr(rs4("TINNO"), 15, " ") & Space(15) & "Despatch To:" & Padr(DRs("name"), 15, " ");
    Else
        Print #a, Space(10) & Space(15) & Space(30) & "Despatch To:" & Padr(DRs("name"), 15, " ");
    End If
    
    If Len(rs4("cgst")) > 0 Then
        Print #a, " CST:" & Padr(rs4("cgst"), 15, " ");
    Else
        Print #a, Space(18);
    End If
    Print #a, Space(1) & Padr(" ", 35, " ")
    Print #a,
    Print #a, Space(63) & Padl("1.00 ", 8, " ")
    descrip = rs3("scrdesc")
    Set rs5 = New Recordset
    Set rs3 = New Recordset
    Print #a,
    Set rs3 = New Recordset
    rs3.Open "select distinct a.prod_code,b.scrdesc,isnull(a.qty,0) AS qty,isnull(a.bed_per,0) AS bed_per,isnull(a.bed_amt,0) AS bed_amt, " & _
              "ISNULL(a.aed_per,0) AS aed_per,isnull(a.aed_amt,0) AS aed_amt,isnull(a.AMOUNT,0) AS value,a.st_per,a.st_amt, " & _
              "a.inv_type,ISNULL(A.RATE,0) AS RATE from ig_winvdt a,ig_scraptype b,ig_scraprate c where a.divcode='" & divcode & "' " & _
              "and a.inv_type='" & RS2("inv_type") & "'  and a.divcode=b.divcode and a.prod_code=b.scrtyp AND a.prod_code = c.scrtyp And a.divcode = c.divcode " & _
              "and a.invOno='" & RS2("invOno") & "'", Cnn, adOpenStatic, adLockBatchOptimistic
    Do While Not rs3.EOF
        
        rate = IIf(Val(rs3!rate) = 0, 0, Val(rs3!rate))
        Sno = Sno + 1
        v1 = 0
        v1 = rs3("VALUE")
        value = IIf(Val(rs3("VALUE")) = 0, 0, Val(rs3("value")))

        Print #a, Space(4) & Padr(rs3("SCRDESC"), 38, " ") & Space(0) & Padr(RS2("bags_det"), 10, " ") & Padl(INF(rs3("QTY"), 3), 8, " ") & Space(3) & Padl(Format(rate, "#0.00"), 8, " ") & Space(2) & Padl(Format(value, "#0.00"), 14, " ")
        
        i = 48
        pack_no = " "
             
        tot1 = tot1 + value
        rs3.MoveNext
        ci = ci + 1
    Loop
        
    For i = 1 To 5 - rs3.RecordCount
      Print #a,
    Next i
      
    t1 = 0
    Set Jk = New Recordset
    'jk.Open "Select ISNULL(A.IT_PER,0) AS ITPER ,isnull(a.st_per,0) as STPER,* from ig_Winvdt A,IG_SCRAPRATE B  where B.SCRTYP=A.PROD_CODE AND A.DIVCODE=B.DIVCODE AND  invono = '" & rs2("Invono") & "' and inv_type = '" & rs2("Inv_Type") & "' and A.divcode='" & divcode & "'", cnn, adOpenStatic
    Jk.Open "Select ISNULL(A.IT_PER,0) AS ITPER ,isnull(a.st_per,0) as STPER,* from ig_Winvdt A where invono = '" & RS2("Invono") & "' and inv_type = '" & RS2("Inv_Type") & "' and A.divcode='" & divcode & "'", Cnn, adOpenStatic
    Bed = IIf(RS2("bed_AMT") = 0, Padl(" ", 19, " "), Padl(Jk("bed_per"), 5, " ")) & "    " & Padl(INF(RS2("bed_amt"), 2), 14, " ")
    Print #a,
    Print #a, Space(73) & Padl(Format(tot1, "#0.00"), 14, " ")
    If Jk("it_amt") > 0 Then
        Print #a, Space(59) & "TDS" & Padl(Jk("itper") & "", 6, " ") & "%" & Space(4) & Padl(INF(RS2("itamt"), 2), 14, " ")
    Else
        Print #a,
    End If
    Print #a, Space(4) & Padr(" ", 40, " ") & Space(20) & IIf(Bed = 0, " ", Bed)
    Print #a, Space(4) & Padr(" ", 40, " ")
    Print #a, Space(3) & Padr(" ", 35, " ") & Space(22) & IIf(IsNull(RS2("aed_amt")), " ", Padl(INF(RS2("aed_amt"), 2), 14, " "))
    
    Dim NotRs As Recordset
    Set NotRs = New Recordset
    NotRs.Open "Select BED_Notify,AED_Notify from IG_Notify ", Cnn, adOpenStatic
    If Not NotRs.EOF Then
        Print #a, Space(4) & NotRs("BED_Notify").value
        Print #a, Space(4) & Padr(NotRs("AED_Notify").value, 30, " ") & Space(1);
    Else
        Print #a,
        Print #a, Space(35);
    End If
    X = Num_To_Word(Round(Val(RS2("totalamt")), 0))
    tot3 = tot1 + RS2!bed_amt + RS2!aed_amt + RS2!cess_amt + RS2!Tax + RS2!Roundoff
    tot1 = tot1 + RS2!bed_amt + RS2!aed_amt + RS2!cess_amt
    totd = Format(RS2!bed_amt + RS2!aed_amt + RS2!cess_amt, "0.00")
    
    If Jk.RecordCount > 0 Then
          Print #a, Space(10) & IIf(totd > 0, Padl(Format(totd, "0.00"), 14, " "), Padl("", 14, " ")) & Space(3) & IIf(RS2("CESS_amt") > 0, Padl(Jk("CESS_PER"), 3, " ") & " ", Space(3) & " ") & Space(7) & IIf(RS2("CESS_amt") > 0, Padl(Format(RS2("CESS_AMT"), "0.00"), 14, " ") & " ", Space(14) & " ")
    Else
        Print #a, Space(10) & IIf(totd > 0, Padl(INF(totd, 2), 14, " "), Padl("", 14, " "))
    End If
    
    If RS2("tax") <> Empty And RS2("tax") <> "0" Then
        Print #a, Space(60) & Padl(Jk("stper") & "", 5, " ") & Space(8) & Padl(INF(RS2("tax"), 2), 14, " ")
    End If
    
    Print #a, Space(62)
    Print #a,
    If RS2("roundoff") = 0 Then
        Print #a,
    Else
        Print #a, Space(77) & Padl(Format(RS2("roundoff"), "0.00"), 10, " ")
    End If
    
    total_amt = IIf(Val(RS2("totalamt")) = 0, 0, Val(RS2("totalamt")))
    Print #a, Space(62) & Space(3) & Space(8) & Chr(27) + "E" & Padl(Format(total_amt, "#0.00"), 14, " ") & Chr(27) + "F"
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
    Print #a,
    
    Print #a, Space(22) + IIf(totd > 0, Padr(Trim(Mid$(Num_To_Word(CStr(totd)), 8, Len(Num_To_Word(CStr(totd))))), 65, " "), "")
    Print #a,
    Print #a, Space(12) + Space(10) + Padr(Trim(Mid$(Num_To_Word(CStr(RS2("totalamt"))), 8, Len(Num_To_Word(CStr(RS2("totalamt")))))), 65, " ")

    Print #a, Chr(18)
    Dim LORs As Recordset
    
    vlor = RS2("carr_Name") 'LORs("lor")
    vlorno = RS2("VehicleNo") 'LORs("lorno")
    vlrno = RS2("Lr_Number") 'LORs("lrno")
    Print #a, Space(17); Padr(vlor, 20, " ") & Space(30) & Format(RS2("RTIME"), "HH:MM")
    Print #a,
    Print #a, Space(17); Padr(vlorno, 15, " ") & Space(35) & Format(RS2("PREp_TIME"), "HH:MM")
    Print #a, Space(11) & Format(RS2("invdt"), "DD/MM/YY")
    Print #a, Space(65) & Padr(" ", 5, " ") & Space(7) & Format(RS2("invdt"), "DD/MM/YY")
    RS2.MoveNext
    k = k + 1
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Chr (12)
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
    If err.Number = 3021 Then
        Close
    End If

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
        For i = 1 To 3 - rs3.RecordCount
          Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
          Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
          Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
          Print #a, Space(2) & Chr(179) & Padr(" ", 5, " ") & Chr(179) & Space(2) & Padr(" ", 33, " ") & Space(9) & Chr(179) & Padr(" ", 11, " ") & Chr(179) & Padr(" ", 7, " ") & Chr(179) & Padr(Status, 16, " ") & Chr(179) & Padr(Status, 14, " ") & Chr(179) & Padr(Status, 17, " ") & Chr(179) & Padr(" ", 12, " ") & Chr(179) & Padr(Status, 20, " ") & Chr(179)
        Next i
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
    If err.Number = 3021 Then
        MsgBox "Please enter the family details for this employee", vbInformation, head
        Close
    End If
    
End Sub
