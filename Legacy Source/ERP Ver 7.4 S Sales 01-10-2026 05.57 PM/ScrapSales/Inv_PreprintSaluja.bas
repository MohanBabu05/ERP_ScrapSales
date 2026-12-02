Attribute VB_Name = "Inv_PreprintSaluja"
Public Sub Inv_PrePrintSEL(U As String, V As String)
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
    " a.cess_amt,a.edu_cessamt,a.hs_cessamt,a.bed_amt,a.aed_amt,a.despatch_to,a.invdt,a.matl_value,a.itamt,a.it_amt,a.sc_Amt,a.itscamt,TCS_AMT,EDU_CESSAMT,HS_CESSAMT,HSCESS_TCSAMT,EDUCESS_TCSAMT,Tax, " & _
    " ca.name as carrier,a.Remarks,a.totalamt from ig_winvhd a,fa_slmas b,ig_area c,ig_area d ,ig_carrier ca where a.divcode='" & divcode & "'  and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.invono between '" & Trim(Mid(V, 1, 8)) & "' " & _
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
    rs4.Open "select slname,add1,add2,isnull(add3,'') as add3,city,pin,isnull(tngst,'') as tngst,isnull(tngstdt,'') as tngstdt, isnull(ecc,' ') as ecc,isnull(cgst,'')as cgst,isnull(cgstdt,'') as cgstdt,rc_no,phone1,TINNO,state from fa_slmas where slcode='" & RS2("party_code") & "'", Cnn, adOpenStatic
        
   Set rs3 = New Recordset
    rs3.Open "select distinct a.product_code,b.description,a.cont_no,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,ISNULL(a.aed_per,0) AS aed_per,a.aed_amt,a.value,a.rate_ex,0 AS rate_units,a.tax_per,a.tax_amt,a.lsc_per,a.lsc_amt,isnull(b.bundle_wt,1) as bundle," & _
            "a.inv_type,E.DESCRIPTION AS NAME,ISNULL(A.RATE_KG,0) AS RATE_KG from ig_rinvdt a,ig_rproduct b,ig_rbodt d,ig_productTYPE E where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "'  and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("invono") & "' AND E.PRODUCT_TYPE=B.PRODUCT_TYPE", Cnn, adOpenStatic, adLockBatchOptimistic

        
    Dim IR As Integer
    IR = 0
    Sno = 0
    'Call RateDecimal
    Set rsc = New Recordset
    rsc.Open "select name,isnull(b.roundoff,0) as round ,isnull(TOTALAMT,0) as total from ig_carrier a,ig_winvhd b where a.carrier_code=b.CARR_CODE and b.invono='" & RS2("invono") & "'", Cnn

    If Not rsc.EOF Then car = rsc(0)
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a, Space(55) & Chr(14) & Padr(Format(Val(Right(RS2("invono"), 6)), "#0000"), 6, " "); Chr(18) & Chr(20) & Space(5) & Chr(27) & "E" & Padr(Format(RS2("invdt"), "DD/MM/YY"), 10, " ") & Chr(27) & "F"
    Dim LORs As Recordset
    Set LORs = New Recordset
    LORs.Open "Select ISNULL(b.name,'') as LOR, ISNULL(a.VEHICLENO,'') as LORNo,'' as lrno, ''  as jjno from IG_wInvHd a, ig_carrier b where a.carr_code=b.carrier_code and a.divcode='" & divcode & "' and a.Inv_type='" & RS2("Inv_type") & "' and a.InvoNo='" & RS2("InvoNo") & "'", Cnn, adOpenStatic
    If Not LORs.EOF Then
    vlor = LORs("lor")
    vlorno = LORs("lorno")
    vlrno = LORs("lrno")
    vjjno = LORs("jjno")
    End If
    Print #a,
    Print #a,
    Print #a, Space(4) & Chr(27) & "E" & Padr(rs4("slname"), 55, " ") & Chr(27) & "F"
    
    If rs4("add1") <> "" Then
        Print #a, Space(4) & Padr(rs4("add1"), 40, " ")
    End If
    Print #a, Space(4) & Padr(rs4("add2"), 40, " ") & Space(15) & Padr(vlor, 20, " ")
    Print #a, Space(4) & Padr(RS2("city") & IIf(IsNull(rs4("pin")), " ", IIf(rs4("PIN") = "", " ", "-" & rs4("pin"))), 40, " ") & Space(15) & Padr(RS2("VEHICLENO"), 20, " ")
    
    If IIf(IsNull(rs4("State")), "", rs4("State")) <> "" Then
        Print #a, Space(4) & Padr(rs4("State"), 40, " ") & Space(15) & Padr(" ", 20, " ")
    Else
        Print #a, Space(4) & Padr("", 40, " ") & Space(15) & Padr("COTTON WASTE", 20, " ")
    End If

    If IIf(IsNull(rs4("PHONE1")), "", rs4("PHONE1")) <> "" Then
        Print #a, Space(4) & Padr(IIf(IsNull(rs4("phone1")), " ", rs4("phone1")), 40, " ")
    End If
    
    Dim DRs As Recordset
    Set DRs = New Recordset
    DRs.Open "Select ISNULL(name,'') as name from IG_area where area_code='" & RS2("despatch_to") & "'", Cnn, adOpenStatic
    If Len(rs4("cgst")) > 0 Then
        Print #a, Space(8) & Padr(rs4("cgst"), 15, " ")
    Else
        Print #a,
    End If
    If Not (IsNull(rs4("TINNO"))) Then
        Print #a, Space(8) & Padr(rs4("TINNO"), 15, " ")
    Else
        Print #a,
    End If
    Print #a,
    Print #a,
    Print #a,
    
    Set rs3 = New Recordset
    rs3.Open "select distinct a.prod_code,b.scrdesc,sum(a.qty) as nett_kgs,sum(a.Amount) as value,sum(a.rate) as rate_ex, " & _
         " isnull(a.bed_per,0) as bed_per,isnull(sum(bed_amt),0) as bed_amt,isnull(a.st_per,0) as tax_per,isnull(sum(st_amt),0) " & _
         " as tax_amt, isnull(sum(cess_amt),0) as cess_amt,isnull(a.EDU_CESSPER,0) as edu_per,isnull(sum(edu_cessamt),0) " & _
         " as edu_amt,  isnull(a.HS_CESSPER,0) as hsc_per,isnull(sum(hs_cessamt),0) as hsc_amt,sum(totalamt)  as total_amt " & _
         " ,isnull(sum(tcs_amt),0) as tcs_amt,isnull(sum(Educess_Tcsamt),0) as ectcs_amt,a.TCS_PER,educess_tcsper, " & _
         " hscess_tcsper, isnull(sum(HScess_Tcsamt),0) as hstcs_amt,a.TCS_PER from ig_winvdt a,ig_scraptype b " & _
         " where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.divcode=b.divcode and a.prod_code=b.scrtyp and " & _
         " a.invono='" & Trim(Mid(V, 1, 8)) & "'   and a.prod_code=b.scrtyp group by a.prod_code,b.scrdesc,a.st_PER,a.bed_per,a.HS_CESSPER, " & _
         " a.EDU_CESSPER,a.tcs_per,educess_tcsper,hscess_tcsper ", Cnn, adOpenStatic
          descrip = rs3("scrdesc")
    i = 1
    Do While Not rs3.EOF
        rate = IIf(Val(rs3!rate_ex) = 0, 0, Val(rs3!rate_ex))
        Sno = Sno + 1
        v1 = 0
        v1 = rs3("VALUE")
        value = IIf(Val(rs3("VALUE")) = 0, 0, Val(rs3("value")))
        Print #a,
        Print #a, Space(4) & Padr(rs3("scrdesc"), 23, " ") & Space(1) & Padl("", 4, " ") & Space(1) & Padl("", 5, " ") & Space(8) & Padl(INF(rs3("nett_kgs"), 3), 8, " ") & Space(2) & Padl(Format(rate, "#0.0000"), 8, " ") & Space(1) & Padl(Format(value, "#0.00"), 15, " ")
        i = i + 2
        pack_no = ""
        tot1 = tot1 + value
        rs3.MoveNext
        ci = ci + 1
        'RSB.MoveNext
    Loop
        
    For i = 1 To 22 - i
      Print #a,
    Next i
    t1 = 0
    
    'Bed = IIf(isnull(RSNOT("bed_per") Or RSNOT("bed_per") = 0), Padl("", 19, " "), Padl(RSNOT("bed_per"), 5, " ")) & Padl(INF(RS2("bed_amt"), 2), 14, " ")
        
    Set rs = New Recordset
   
            
     rs.Open "select distinct sum(a.qty) as nett_kgs,sum(a.Amount) as value,sum(a.rate) as rate_ex, " & _
         " isnull(a.bed_per,0) as bed_per,isnull(sum(bed_amt),0) as bed_amt,isnull(a.st_per,0) as tax_per,isnull(sum(st_amt),0) " & _
         " as tax_amt, isnull(sum(cess_amt),0) as cess_amt,isnull(a.EDU_CESSPER,0) as edu_per,isnull(sum(edu_cessamt),0) " & _
         " as edu_amt,  isnull(a.HS_CESSPER,0) as hsc_per,isnull(sum(hs_cessamt),0) as hsc_amt,sum(totalamt)  as total_amt " & _
         " ,isnull(sum(tcs_amt),0) as tcs_amt,isnull(sum(Educess_Tcsamt),0) as ectcs_amt,a.TCS_PER,educess_tcsper, " & _
         " hscess_tcsper, isnull(sum(HScess_Tcsamt),0) as hstcs_amt,a.TCS_PER from ig_winvdt a" & _
         " where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and  " & _
         " a.invono='" & Trim(Mid(V, 1, 8)) & "'   group by a.st_PER,a.bed_per,a.HS_CESSPER, " & _
         " a.EDU_CESSPER,a.tcs_per,educess_tcsper,hscess_tcsper", Cnn, adOpenStatic
    
    Print #a,
    If tot1 <> Empty And tot1 <> "0" Then
    If RS2("remarks") <> Empty And RS2("remarks") <> "" Then
        Print #a, Space(3) & "Payment :" & Padr(RS2("Remarks"), 50, "") & Space(7) & Padl(INF(tot1, 2), 14, " ")
        Print #a,
        Else
        Print #a, Space(59) & Space(7) & Padl(INF(tot1, 2), 14, " ")
        Print #a,
    End If
    End If
    
    X = Num_To_Word(Round(Val(rs("total_amt")), 0))
    tot3 = tot1 + rs!bed_amt + rs!cess_amt + rs!tax_Amt + RS2!Roundoff
    tot1 = tot1 + rs!bed_amt + rs!cess_amt
    totd = rs!bed_amt + rs!cess_amt
    
    If (RS2("bed_amt") <> Empty And RS2("bed_amt") <> "0") Then
        Print #a, Space(61) & Padl(rs("bed_per") & "%", 3, " ") & Space(5) & Padl(INF((RS2("bed_amt")), 2), 14, " ")
        Print #a,
    Else
        Print #a,
        Print #a,
    End If
    If (RS2("EDU_CESSAMT") <> Empty And RS2("EDU_CESSAMT") <> "0") Or (RS2("HS_CESSAMT") <> Empty And RS2("HS_CESSAMT") <> "0") Or (rs("cess_amt") <> Empty And RS2("cess_amt") <> "0") Then
        Print #a, Space(61) & Padl(rs("edu_per") & "%", 3, " ") & Space(5) & Padl(INF(Val(RS2("EDU_CESSAMT")) + Val(RS2("HS_CESSAMT")) + Val(RS2("cess_amt")), 2), 14, " ")
        Print #a,
    Else
        Print #a,
    End If
    If RS2("tax") <> Empty And RS2("tax") <> "0" Then
        Print #a, Space(58) & Padl(rs("tax_per") & "%", 3, " ") & Space(5) & Padl(INF(RS2("tax"), 2), 14, " ")
        Print #a,
    Else
        Print #a,
        Print #a,
    End If
       
        Print #a, Space(11) & "EXEMPTED  " & Space(40)
        Print #a,
        Print #a,
        Print #a, Space(1) & Chr(15) & Padr(Trim(Mid$(Num_To_Word(CStr(rs("total_amt"))), 8, Len(Num_To_Word(CStr(rs("total_amt")))))), 65, " ") & Chr(18)
    
    If (RS2("tcs_amt") <> Empty And RS2("tcs_amt") <> "0") Or (RS2("EDUCESS_TCSAMT") <> Empty And RS2("EDUCESS_TCSAMT") <> "0") Or (RS2("HSCESS_TCSAMT") <> Empty And RS2("HSCESS_TCSAMT") <> "0") Then
         Print #a, Space(58) & Padr(rs("tcs_per") & "%", 8, " ") & Padl(INF((Val(RS2("tcs_amt")) + Val(RS2("EDUCESS_TCSAMT")) + Val(RS2("HSCESS_TCSAMT"))), "2"), 14, " ")
    End If
    If RS2("roundoff") = 0 Then
       Print #a, Space(85)
    Else
        Print #a, Space(56) & Padr("Round off.", 10, " ") & Padl(Format(RS2("roundoff"), "0.00"), 14, " ")
    End If
    total_amt = IIf(Val(RS2("totalamt")) = 0, 0, Val(RS2("totalamt")))
    Print #a, Space(56) & Space(2) & Space(7) & Chr(27) + "E" & Padl(Format(total_amt, "#0.00"), 15, " ") & Chr(27) + "F"
    Print #a, Space(85)
    aa = "": B = 0:
    RS2.MoveNext
    k = k + 1
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a,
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
    If err.Number = 3021 Then
        'MsgBox "Please enter the family details for this employee", vbInformation, head
        Close
    End If

End Sub

