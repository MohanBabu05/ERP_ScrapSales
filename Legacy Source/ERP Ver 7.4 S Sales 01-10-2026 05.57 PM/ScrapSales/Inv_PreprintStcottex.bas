Attribute VB_Name = "Inv_PreprintStcottex"
Public Sub SCRAPInv_PrePrintSTCotex(U As String, V As String)
On Error Resume Next
Dim va As Integer
Dim edu, hsc, cess, Tax, Bed, Kgs, gkgs, tot_value, tcs, econtcs, hsontcs As Double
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
Dim taxtype As String

per = Right(Trim(U), 2)
Set RS2 = New Recordset

RS2.Open "select distinct(a.invono),a.inv_type,a.pay_mode,a.cess_amt,a.edu_cessamt,a.despatch_to,a.cex_inv_no,a.invdt,a.party_code,b.slname,isnull(b.cgst,0) as cgst,b.cgstdt,b.add1," & _
    " isnull(b.add2,'') as add2,isnull(b.add3,'') as add3,isnull(c.name,'')as  city, a.cons_add1,a.cons_add2,a.cons_add3, " & _
    " a.cons_add4,isnull(a.lr_number,'') as lr_no,a.lrdate,isnull(a.prep_time,' ') ptime,isnull(a.rem_time,' ') rtime, " & _
    " a.del_date,a.vehicleno,a.inv_type,isnull(C.NAME,' ') despto,d.name,roundoff,B.rc_no,  b.slname,b.add1,b.add2, " & _
    " isnull(b.add3,'') as add3,b.city,b.pin,isnull(b.tngst,'') as tngst,isnull(b.tngstdt,'') as tngstdt, " & _
    " isnull(b.ecc,' ') as ecc,isnull(b.cgst,'')as cgst,isnull(b.cgstdt,'') as cgstdt,b.rc_no,b.phone1,b.TINNO, " & _
    " ca.name as carrier,a.Remarks from ig_winvhd a,fa_slmas b,ig_area c,ig_area d ,ig_carrier ca where a.divcode='" & divcode & "'  and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.invono between '" & Trim(Mid(V, 1, 8)) & "' " & _
    " and '" & Trim(Mid(V, 1, 8)) & "' and a.Party_code=b.slcode and b.areacode *=d.area_code and a.despatch_to *=c.area_code and a.carr_code*=ca.carrier_code order by a.invono ", Cnn, adOpenStatic

If RS2.EOF = True Then
    MsgBox "No Records found for selected Invoice Number", vbInformation, head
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

Do While Not RS2.EOF
    tot1 = 0
    tot2 = 0
    tot3 = 0


    Set rs3 = New Recordset
    rs3.Open "select distinct a.product_code,b.description,a.cont_no,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,ISNULL(a.aed_per,0) AS aed_per,a.aed_amt,a.value,a.rate_ex,0 AS rate_units,a.tax_per,a.tax_amt,a.lsc_per,a.lsc_amt,isnull(b.bundle_wt,1) as bundle," & _
            "a.inv_type,E.DESCRIPTION AS NAME,ISNULL(A.RATE_KG,0) AS RATE_KG from ig_rinvdt a,ig_rproduct b,ig_rbodt d,ig_productTYPE E where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "'  and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("invono") & "' AND E.PRODUCT_TYPE=B.PRODUCT_TYPE", Cnn, adOpenStatic, adLockBatchOptimistic

    Dim IR As Integer
    IR = 0
    Sno = 0

    Set rsc = New Recordset
    rsc.Open "select name,isnull(b.roundoff,0) as round ,isnull(TOTALAMT,0) as total from ig_carrier a,ig_winvhd b where a.carrier_code=b.CARR_CODE and b.invono='" & RS2("invono") & "'", Cnn
    
    If Not rsc.EOF Then car = rsc(0)
    If k <> 1 Then
        Print #a,
    End If
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    'Print #a,

    Dim AgRs As Recordset
    Set AgRs = New Recordset
    AgRs.Open "Select ISNULL(Abbr,'') as Abbr from FA_SlMAs where SlCode='" & RS2(1) & "'", Cnn, adOpenStatic
    If Not AgRs.EOF Then VAgentAbbr = AgRs(0).value


    Print #a, Space(55) & Space(0) & Chr(27) & Chr(87) & "1" & Padr(Format(Val(Right(RS2("invono"), 6)), "#0000"), 6, " ") & Chr(27) & Chr(87) & "0" & Space(10) & Padr(Format(RS2("invDt"), "DD/MM/YY"), 10, " ")
    Print #a,
    Print #a,
    Print #a, Space(78) & Padr(RS2("vehicleno"), 12, "")
    Print #a, Chr(18) & Space(12) & Chr(27) & "E" & Padr(RS2("slname"), 45, " ") & Chr(27) & "F" & Padr("", 10, " ") & Space(1) & Padr("", 8, " ") & Space(2) & Padr(Format(RS2("DEL_Date"), "DD-MM-YY"), 10, " ")
    Print #a, Space(12) & Padr(RS2("add1"), 40, " ")
    Print #a, Space(12) & Padr(RS2("add2"), 40, " ") & Space(3) & Chr(15) & Padr(RS2("CARRIER"), 36, "") & Chr(18) & Space(2) & Padr(RS2("DESPTO"), 20, "")
    Print #a, Space(12) & Padr(RS2("city") & IIf(IsNull(RS2("pin")), " ", IIf(RS2("PIN") = "", " ", "-" & RS2("pin"))), 30, " ")
    If IIf(IsNull(RS2("PHONE1")), "", RS2("PHONE1")) <> "" Then
        Print #a, Space(12) & "PH. NO :" & Padr(IIf(IsNull(RS2("phone1")), " ", RS2("phone1")), 35, " ")
    Else
        Print #a,
    End If
    Print #a, Space(60) & Padr(RS2("Remarks"), 50, "")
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
         " a.EDU_CESSPER,a.tcs_per,educess_tcsper,hscess_tcsper ORDER BY A.prod_code ", Cnn, adOpenStatic
         
         
    Bed = 0: edu = 0: hsc = 0: cess = 0: Tax = 0: Kgs = 0: tot_value = 0
    Dim j As Integer
    j = 0
    Do While Not rs3.EOF

        rate = IIf(Val(rs3!rate_ex) = 0, 0, Val(rs3!rate_ex))
        Bed = Bed + rs3("bed_amt")
        edu = edu + rs3("edu_amt")
        hsc = hsc + rs3("hsc_amt")
        cess = cess + rs3("Cess_amt")
        Tax = Tax + rs3("tax_amt")
        tot = tot + rs3("total_amt")
        bed_per = rs3("bed_per")
        tax_per = rs3("tax_per")
        EDU_per = rs3("edu_per")
        hsc_per = rs3("hsc_per")
        Kgs = Kgs + rs3("nett_kgs")
        tot_value = tot_value + rs3("value")
        Set rs = New Recordset
        rs.Open " select a.state_code""DivState"",b.state_code""STState"" from pp_divmas a, fa_slmas b where divcode='" & divcode & "' and b.slcode='" & RS2("party_code") & "'", Cnn
        If rs("DivState") = rs("STState") Then
            taxtype = "VAT"
        Else
            taxtype = "CST"
        End If
        tcs = tcs + rs3("TCS_amt")
        tcs_per = rs3("tcs_per")
        ectcs = ectcs + rs3("ectcs_amt")
        ectcs_per = rs3("educess_tcsper")
        hstcs = hstcs + rs3("hstcs_amt")
        hstcs_per = rs3("hscess_tcsper")
        'fwd = RS2("PACKING_CHRG")
        Sno = Sno + 1
        value = IIf(Val(rs3("VALUE")) = 0, 0, Val(rs3("value")))
        Print #a,
        Print #a, Space(12) & Padr(rs3("scrdesc"), 32, " ") & Space(2) & Padl(" ", 4, " ") & Space(4) & Padl(Format(rs3("nett_kgs"), "#.000"), 8, " ") & " Kg" & Space(1) & Padl(Format(rate, "#0.00"), 8, " ") & Space(2) & Padl(Format(value, "#0.00"), 14, " ")
        Print #a, Space(12) & Padr(" ", 32, " ") & Space(2) & Padl(" ", 4, " ") & Space(5) & Padl(INF("", 0), 7, " ") & " No" & Space(1) & Padl(" ", 8, " ") & Space(2) & Padl(" ", 14, " ")
        j = j + 3
        i = 48
'        Set jk = New Recordset
'        jk.Open "Select a.tariffhead,b.description from ig_rproduct a,ig_producttype b where a.product_type =  b.product_type and a.divcode = '" & divcode & "' and a.product_code = '" & rs3("prod_code") & "'", cnn, adOpenStatic
'        If jk.EOF = False Then
'            Print #a, Space(14) & Padr(jk("description"), 28, " ")
'            j = j + 1
'            If isnull(jk("TariffHead")) = False Then
'                Print #a, Space(14) & "TERIFF HEAD: " & Padr(jk("TariffHead"), 28, " ")
'                j = j + 1
'            End If
'        End If
'        Set jk1 = New Recordset
'        jk1.Open "Select b.lot_code,spack_no, epack_no,c.description as PackNOtype from ig_rbohd a inner join ig_rbodt b on a.divcode = b.divcode and  a.bo_no = b.bo_no and a.bo_type = b.bo_type" & _
'                 " inner join ig_packnotype c on b.packno_code=c.packno_code and a.divcode=c.divcode  where  a.divcode = '" & divcode & "' and " & _
'                 " b.product_code ='" & rs3("prod_code") & "'and a.inv_no = '" & RS2("invono") & "' and a.inv_type = '" & RS2("inv_type") & "'", cnn, adOpenStatic
'
'        If jk1.EOF = False Then
'            Print #a, Space(14) & "PKG IN " & Padr(jk1("packnotype"), 30, " ")
'            j = j + 1
'        End If
        rs3.MoveNext
    Loop
    Print #a,
    Print #a,
    j = j + 2
    If Bed > 0 Then
      Print #a, Space(30) & Padl("BED ", 24, " ") & Space(18) & Padr(bed_per & "%", 4, " ") & Padl(INF(Bed, 2), 14, " ")
      j = j + 1
    End If
    If edu > 0 Then
        Print #a, Space(30) & Padl("ED CESS ", 24, " ") & Space(18) & Padr(EDU_per & "%", 4, " ") & Padl(INF(edu, 2), 14, " ")
        j = j + 1
    End If
    If hsc > 0 Then
        Print #a, Space(30) & Padl("HIGER ED CESS", 24, " ") & Space(18) & Padr(hsc_per & "%", 4, " ") & Padl(INF(hsc, 2), 14, " ")
        j = j + 1
    End If
    If Tax > 0 Then
        Print #a, Space(30) & Padl(taxtype, 24, " ") & Space(18) & Padr(tax_per & "%", 4, " ") & Padl(INF(Tax, 2), 14, " ")
        j = j + 1
    End If
    If tcs > 0 Then
        Print #a, Space(30) & Padl("TCS ", 24, " ") & Space(18) & Padr(tcs_per & "%", 4, " ") & Padl(INF(tcs, 2), 14, " ")
       j = j + 1
    End If
    If ectcs > 0 Then
        Print #a, Space(30) & Padl("EC on TCS ", 24, " ") & Space(18) & Padr(ectcs_per & "%", 4, " ") & Padl(INF(ectcs, 2), 14, " ")
        j = j + 1
    End If
    If hstcs > 0 Then
      Print #a, Space(30) & Padl("HS on TCS ", 24, " ") & Space(18) & Padr(hstcs_per & "%", 4, " ") & Padl(INF(hstcs, 2), 14, " ")
      j = j + 1
    End If
    If fwd > 0 Then
      Print #a, Space(30) & Padl("Packing Charge", 24, " ") & Space(18) & Padr(" ", 4, " ") & Padl(INF(fwd, 2), 14, " ")
      j = j + 1
    End If
    Do While j <= 24
        Print #a,
        j = j + 1
    Loop
    Print #a, Space(44) & "Total" & Padl(Format(Kgs, "#.000"), 13, " ") & " Kg" & Space(11) & Padl(INF(tot, 2), 14, "") '73
    Print #a,
    Print #a, Space(64) & "NET AMOUNT:-" & Padl(INF(tot_value, 2), 14, " ")
    Print #a,
    Print #a, Space(10) + Padr(Trim(Mid$(Num_To_Word(CStr(tot)), 8, Len(Num_To_Word(CStr(tot))))), 65, " ")
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    Print #a, Space(74) & Padl(Format(gkgs, "#.000"), 16, "")
    Print #a, Space(10); Chr(15) & "Buyer's VAT TIN/Sales TAX No. :" & Padr(RS2("TINNo"), 20, " ") & Space(40) & "Date & Time  :"; Format(RS2("invdt"), "dd-mm-yy") & " at " & Format(RS2("rtime"), "HH:MM") & Chr(18)
    Print #a, Chr(18)

    RS2.MoveNext
    k = k + 1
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





