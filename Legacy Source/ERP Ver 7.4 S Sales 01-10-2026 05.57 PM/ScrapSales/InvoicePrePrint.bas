Attribute VB_Name = "InvoicePrePrint"
Public Sub ScrapInvPrePrint(a As String)
On Error Resume Next
Dim va As Integer
Dim rs As New Recordset
Dim rs1 As Recordset
Dim rs2 As Recordset
Dim rs3 As Recordset
Dim rs4 As Recordset
Dim rs5 As Recordset
Dim HHAD As String
Dim memtax As String
Dim rup1 As String
Dim rup2 As String
Dim rup3 As String
Dim rup4 As String
Dim x As String
Dim sno As Integer
Dim crdate As String
Dim crdate1 As String
Dim descrip As String
Set Cnn = New Connection
Cnn.Open connectstring
Dim tot  As Double
Dim TotValue As Double
Dim tot2 As Double
Dim tot3 As Double
Dim per As String
Dim RemTime, PreTime, VehicleNo As String
Dim totvalue1, totvalue2 As Double
Dim I As Integer
per = Right(Trim(U), 2)
Set rs2 = New Recordset
rs2.Open "select distinct a.invono,right(a.prep_time,8)as ptime,right(a.rem_time,8)as rtime,a.prep_time,a.rem_time,a.credit_day,a.pay_mode," & _
         " a.cess_amt,a.del_date,a.invdt as date,a.party_code as cust_code,a.bed_amt,a.aed_amt,a.tax as tax_amt,a.totalamt,a.Cess_Amt,  " & _
         " a.cons_add1,a.cons_add2,a.cons_add3,a.cons_add4,isnull(a.lr_number,'') as lr_no,a.lrdate as lr_date,isnull(a.prep_time,' ') ptime,isnull(a.rem_time,' ') rtime,isnull(a.vehicleno,'') as vehicle_no,A.PREp_TIME,A.REM_TIME,A.DEL_Date  " & _
         " from ig_winvhd a,fa_slmas b,ig_area c,ig_area d  where a.divcode='" & divcode & "' and a.invono = '" & a & "' and b.areacode *=d.area_code and a.party_code=b.slcode order by a.invono", Cnn, adOpenStatic
If rs2.EOF = True Then
    MsgBox "No Records found for selected Invoice Number", vbInformation, head
    Exit Sub
End If
VehicleNo = rs2("vehicle_no")
RemTime = rs2!rem_time
PreTime = rs2!Prep_Time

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

'    Do While Not rs2.EOF
        tot1 = 0
        tot2 = 0
        tot3 = 0

        Set rs4 = New Recordset
        rs4.Open "select slname,add1,add2,isnull(add3,'') as add3,city,pin,isnull(tngst,'') as tngst,isnull(tngstdt,'') as tngstdt, isnull(ecc,' ') as ecc,isnull(cgst,'')as cgst,isnull(cgstdt,'') as cgstdt,rc_no,phone1,tinno from fa_slmas where slcode='" & rs2("cust_code") & "'", Cnn, adOpenStatic
        
        Set rs3 = New Recordset
         rs3.Open "select distinct a.prod_code,e.scrdesc as description,a.qty as nett_kgs,a.bed_amt,a.aed_per as aed_per ,a.aed_amt,a.amount as value,a.rate as rate_ex " & _
                  " from ig_winvdt a,IG_scrapTYPE E where a.divcode='" & divcode & "'  and a.prod_code=e.scrtyp and a.invono='" & rs2("invono") & "'", Cnn, adOpenStatic, adLockBatchOptimistic

          
        Dim IR As Integer
        IR = 0
        sno = 0
        
        Set rsc = New Recordset
        rsc.Open "select name,lr_number,isnull(totalamt,0) as total from ig_carrier a,ig_winvhd b where a.carrier_code=b.carr_code and b.invono='" & rs2("invono") & "'", Cnn

 If Not rsc.EOF Then car = rsc(0)
    Print #a,
    Print #a,
    Print #a,
    Print #a, (CENTRE(divname, 90, " "))
    Print #a,
    Print #a,
    Print #a,
    Print #a, Space(14) & Space(0) & Chr(27) & Chr(87) & "1" & Padr(Format(Val(Right(rs2("invono"), 6)), "#0000"), 6, " ") & Chr(27) & Chr(87) & "0" & Space(43) & Chr(27) & Chr(87) & "1" & Padr(Format(rs2("Date"), "DD/MM/YY"), 10, " ") & Chr(27) & Chr(87) + "0"
    Print #a,
    
    Print #a, Space(10) & Chr(27) & "E" & Padr(rs4("slname"), 45, " ") & Space(5); Chr(27) + "F" & Chr(27)
    If rs4("ADD1") <> " " Then
        Print #a, Space(10) + Padr(CStr(rs4("add1")), 42, " ")
    Else
        Print #a,
    End If
    If rs4("ADD2") <> " " Then
        Print #a, Space(10) + Padr(CStr(rs2("add4")), 42, " ") + Padl(" ", 2, " ") + Space(2) + Padl(" ", 2, " "); Space(12)
    Else
        Print #a,
    End If
    
    If Not (IsNull(rs4("add3") & " ")) Then
        Print #a, Space(10) + Padr(rs4("add3"), 25, " ")
    Else
        Print #a,
    End If
    If Not IsNull(rs4("City") & " ") Then
       Print #a, Space(10) + Padr(rs4("City"), 25, " ")
    Else
        Print #a,
    End If
    If Not IsNull(rs4!TINNO & " ") Then
        Print #a, Space(10) + Padr("TIN NO : " & rs4("TinNo"), 30, " ")
    Else
        Print #a,
    End If
    
    Print #a,
    Print #a, Space(4) & Space(38) & Space(2) & Padl(" ", 4, " ") & Space(4) & Padl(" ", 8, " ") & Space(3) & Padl("1.00", 8, " ") & Space(2) & Padl(" ", 14, " ")
    
    crdate = rs2("cr_days")
    crdate1 = DateAdd("d", crdate, rs2("date"))
    descrip = rs3("description")
    Set rs3 = New Recordset
    rs3.Open " select distinct a.prod_code,b.scrdesc as description,sum(a.Qty) as nett_kgs,sum(a.amount) as value,sum(a.rate) as rate_ex,B.scrTYP  from ig_winvdt a,ig_scraptype b where " & _
             " a.divcode=b.divcode AND a.divcode='" & divcode & "' and  a.prod_code=b.scrtyp and a.invono='" & rs2("invono") & "'" & _
             " group by a.prod_code,b.scrdesc,B.scrtyp ORDER BY A.prod_code", Cnn, adOpenStatic

    C1 = 0
        Do While Not rs3.EOF
            rate1 = Val(rs3!rate_ex)
            sno = sno + 1
            V = 0
            V = rs3("VALUE")
            Print #a, Space(4) & Padr(rs3("description"), 38, " ") & Space(2) & Padl(" ", 4, " ") & Space(4) & Padl(INF(rs3("nett_kgs"), 2), 8, " ") & Space(3) & Padl(Format(rs3!rate_ex, "#0.00"), 8, " ") & Space(2) & Padl(Format(rs3!value, "#0.00"), 14, " ")
            C1 = C1 + 1
            Set commodity = New Recordset
            commodity.Open "SELECT scrdesc as DESCRIPTION FROM IG_scrapTYPE WHERE scrtyp='" & rs3("scrtyp") & "' ", Cnn, adOpenStatic
            commodity.MoveFirst
            TotValue = tot1 + rs3!value
            rs3.MoveNext
            ci = ci + 1
        Loop
        For I = 1 To 5 - rs3.RecordCount
           Print #a,
        Next I
        Print #a,
        Print #a,
        Print #a, Space(73) + Padl(Format(TotValue, "#0.00"), 14, " ")
        Print #a, Space(60) + Padr("VAT ", 4, " ") + Space(1) + Padl(TaxAmt, 2, " ") + Space(6) + Padl(CStr(INF(rs2("TAX_AMT"), 2)), 14, " ")
        Print #a,
        
        Print #a, Space(83) + IIf(rs2!bed_amt = 0, Format(rs2!bed_amt, "0.00"), Padl(CStr(INF(rs2("Bed_AMT"), 2)), 14, " "))
        Print #a,
        Print #a, Space(60) + Padr("CESS ", 4, " ") + Space(13) + Space(6) + IIf(rs2!cess_amt = 0, Format(rs2!cess_amt, "0.00"), Padl(INF(rs2!cess_amt, 2), 14, " "))
        Print #a,
        Print #a,
        Print #a, Space(30) + "NIL"
        Print #a, Space(15) + "NIL"
        Print #a, Space(15) + "NIL"
        total_amt = IIf(Val(rs2("totalamt")) = 0, 0, Val(rs2("totalamt")))
        Print #a, Space(15) + "NIL" + Space(55) + Chr(27) + "E" & Padl(Format(total_amt, "#0.00"), 14, " ") & Chr(27) + "F"
        Print #a, Space(85)
        Print #a,
        Print #a,
        Print #a,
        Print #a,
        Print #a,
        Print #a,
        totd = rs2!bed_amt + rs2!aed_amt + rs2!cess_amt
        d = Num_To_Word(TotValue)
        'Print #a, Space(22) + IIf(totd > 0, Padr(Trim(Mid$(Num_To_Word(CStr(totd)), 8, Len(Num_To_Word(CStr(totd))))), 65, " "), "")
        Print #a,
        Print #a,
        Print #a,
        Print #a, Space(12) + Space(10) + Padr(Trim(Mid$(Num_To_Word(CStr(total_amt)), 8, Len(Num_To_Word(CStr(total_amt))))), 65, " ")
        Print #a, Chr(18)
    
        Print #a, Space(17) & Padr(VehicleNo, 16, " ") & Space(33) & Format(RemTime, "HH:MM")
        Print #a,
        Print #a, Space(66) & Format(PreTime, "HH:MM")
        Print #a, Space(8) & Format(Date, "DD/MM/YY")
        Print #a,
        Print #a,
        Print #a,
        Print #a, Chr(12)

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
    Exit Sub
er1:
    If Err.Number = 3021 Then
        MsgBox "Please enter the family details for this employee", vbInformation, head
        Close
    End If

End Sub
Public Sub InvoicePrePrint1(a As String)
On Error Resume Next
Dim va As Integer
Dim rs As New Recordset
Dim rs1 As Recordset
Dim rs2 As Recordset
Dim rs3 As Recordset
Dim rs4 As Recordset
Dim rs5 As Recordset
Dim HHAD As String
Dim memtax As String
Dim rup1 As String
Dim rup2 As String
Dim rup3 As String
Dim rup4 As String
Dim x As String
Dim sno As Integer
Dim crdate As String
Dim crdate1 As String
Dim descrip As String
Set Cnn = New Connection
Cnn.Open connectstring
Dim tot  As Double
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
Dim I As Integer
per = Right(Trim(U), 2)
Set rs2 = New Recordset
'rs2.Open "select a.inv_no,right(a.pre_time,8)as ptime,right(a.rem_time,8)as rtime,a.pre_time,a.rem_time,a.cr_days,a.pay_mode," & _
'" a.cess_amt,a.pla_bed,a.pla_aed,a.rg23a_bed,a.delivery_dt,a.despatch_to,a.bo_no,isnull(a.freight,0) as freight,isnull(a.ins_amt,0) AS INS ,a.cex_inv_no,a.date,a.cust_code,a.matl_value,isnull(a.charity,0) AS CHARITY,a.bed_amt,a.aed_amt,a.tax_amt,a.lsc_amt,a.total_amt,b.slname,isnull(b.cgst,0) as cgst,b.cgstdt,b.add1,isnull(b.add2,'') as add2,isnull(b.add3,'') as add3,isnull(c.name,'')as  city, " & _
'" a.cons_add1,a.cons_add2,a.cons_add3,a.cons_add4,isnull(a.lr_no,'') as lr_no,a.lr_date,isnull(a.pre_time,' ') ptime,isnull(a.rem_time,' ') rtime,a.pla_no,a.rg23a_no,a.rg23c_no,a.rnd_off,isnull(a.cess_per,0) cp,isnull(a.ins_per,0) ip,a.inv_type,isnull(a.vehicle_no,'') as vehicle_no,isnull(C.NAME,' ') despto,e.ordrefno,e.ordredate,d.name,RND_OFF,isnull(a.brok_code,'') brcode,n.BED_NOTIFY ,B.rc_no,A.PRE_TIME,A.REM_TIME,A.DELIVERY_DT,A.INS_AMT,e.orderno,e.orderdate,a.fwd_chrg  " & _
'" from ig_invhd a,fa_slmas b,ig_area c,ig_area d ,ig_bohd e, ig_notify n where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(u, 1, 2)) & "' and a.inv_no between '" & Trim(Mid(v, 1, 8)) & "' and '" & Trim(Mid(W, 1, 8)) & "' and a.cust_code=b.slcode and b.areacode *=d.area_code and a.despatch_to *=c.area_code and a.inv_no*=e.inv_no and a.inv_type*=e.inv_type and a.CEX_INV_TYPE *= n.NOTIFY_CODE order by a.inv_no", cnn, adOpenStatic

'comment by M.Kavitha
'rs2.Open "select distinct a.invono,right(a.prep_time,8)as ptime,right(a.rem_time,8)as rtime,a.prep_time,a.rem_time,a.credit_day,a.pay_mode," & _
         " a.cess_amt,a.del_date,a.invdt as date,a.party_code as cust_code,a.bed_amt,a.aed_amt,a.tax as tax_amt,a.totalamt, " & _
         " a.cons_add1,a.cons_add2,a.cons_add3,a.cons_add4,isnull(a.lr_number,'') as lr_no,a.lrdate as lr_date,isnull(a.prep_time,' ') ptime,isnull(a.rem_time,' ') rtime,isnull(a.vehicleno,'') as vehicle_no,A.PREp_TIME,A.REM_TIME,A.DEL_Date  " & _
         " from ig_winvhd a,fa_slmas b,ig_area c,ig_area d  where a.divcode='" & divcode & "' and a.invono = '" & a & "' and b.areacode *=d.area_code and a.party_code=b.slcode order by a.invono", cnn, adOpenStatic

rs2.Open "select distinct a.invono,right(a.prep_time,8)as ptime,right(a.rem_time,8)as rtime,a.prep_time,a.rem_time,a.credit_day,a.pay_mode," & _
         " a.cess_amt,a.del_date,a.invdt as date,a.party_code as cust_code,a.bed_amt,a.aed_amt,a.tax as tax_amt,a.totalamt, " & _
         " a.cons_add1,a.cons_add2,a.cons_add3,a.cons_add4,isnull(a.lr_number,'') as lr_no,a.lrdate as lr_date,isnull(a.prep_time,' ') ptime,isnull(a.rem_time,' ') rtime,isnull(a.vehicleno,'') as vehicle_no,A.PREp_TIME,A.REM_TIME,A.DEL_Date  " & _
         " from ig_winvhd a " & _
         " inner join fa_slmas b on a.party_code=b.slcode" & _
         " left join ig_area d on b.areacode=d.area_code where a.divcode='" & divcode & "' and a.invono = '" & a & "' order by a.invono", Cnn, adOpenStatic

If rs2.EOF = True Then
    MsgBox "No Records found for selected Invoice Number", vbInformation, head
    Exit Sub
End If
lorr = rs2("vehicle_no")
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
Open "C:\PPINV.TXT" For Output As #a
SR = CStr(pdate) + Space(2)
pg1 = 1
va = 1

Set rs1 = New Recordset
rs1.Open "select divname,add1,add2,isnull(add3,'') as add3,city,rc_no,pincode,phone1,fax,isnull(tngst,'') as tngst,isnull(tngstdt,'') as tngstdt,isnull(cgst,'') as cgst,isnull(cgstdt,'') as cgstdt ,ce_code,range,range_addr1,range_addr2,range_addr3,division,isNull(division_addr1,'') as division_addr1,isNull(division_addr2,'') as division_addr2,isnull(division_addr3,'') as division_addr3,collectorate,pincode from pp_divmas where divcode='" & divcode & "'", Cnn, adOpenStatic

    Do While Not rs2.EOF
        tot1 = 0
        tot2 = 0
        tot3 = 0
 
        Set rs4 = New Recordset
        rs4.Open "select slname,add1,add2,isnull(add3,'') as add3,city,pin,isnull(tngst,'') as tngst,isnull(tngstdt,'') as tngstdt, isnull(ecc,' ') as ecc,isnull(cgst,'')as cgst,isnull(cgstdt,'') as cgstdt,rc_no,phone1,tinno from fa_slmas where slcode='" & rs2("cust_code") & "'", Cnn, adOpenStatic
        
        Set rs3 = New Recordset
         'rs3.Open "select distinct a.product_code,b.description,a.cont_no,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,ISNULL(a.aed_per,0) AS aed_per,a.aed_amt,a.value,a.rate_ex,0 AS rate_units,a.tax_per,a.tax_amt,a.lsc_per,a.lsc_amt,isnull(b.bundle_wt,1) as bundle," & _
        '"a.inv_type,E.DESCRIPTION AS NAME from ig_invdt a,ig_product b,ig_bodt d,IG_PRODUCTTYPE E where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(u, 1, 2)) & "'  and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & rs2("inv_no") & "' AND E.PRODUCT_TYPE=B.PRODUCT_TYPE", cnn, adOpenStatic, adLockBatchOptimistic
         rs3.Open "select distinct a.prod_code,e.scrdesc as description,a.qty as nett_kgs,a.bed_amt,a.aed_per as aed_per ,a.aed_amt,a.amount as value,a.rate as rate_ex " & _
                  " from ig_winvdt a,IG_scrapTYPE E where a.divcode='" & divcode & "'  and a.prod_code=e.scrtyp and a.invono='" & rs2("invono") & "'", Cnn, adOpenStatic, adLockBatchOptimistic

          
        Dim IR As Integer
        IR = 0
        sno = 0
        
        Set rsc = New Recordset
        rsc.Open "select name,lr_number,isnull(totalamt,0) as total from ig_carrier a,ig_winvhd b where a.carrier_code=b.carr_code and b.invono='" & rs2("invono") & "'", Cnn
        'Set rsnot = New Recordset
    ''doutt    rsnot.Open "select a.bed_notify,a.aed_notify,b.cone_wt,b.tariffhead,c.description type,c.bed_per,c.aed_per,c.cess_per,d.lsc_per,d.tax_per,e.description from ig_notify a," & _
        "ig_product b,ig_producttype c,ig_invdt d ,ig_tax e where d.inv_no= '" & rs2(0) & "' and d.inv_type='" & rs2("inv_type") & "' and b.product_code = d.product_code and c.product_type = b.product_type and a.product_cat = c.product_cat and d.divcode = '" & divcode & "' and b.ltax_code=e.tax_code and  d.divcode=b.divcode and b.divcode='" & divcode & "'", cnn, adOpenStatic

        If Not rsc.EOF Then car = rsc(0)

            Print #a,
            Print #a,
            Print #a,
            Print #a,
            Print #a,
            Print #a,
            Print #a, Chr(15)
            Print #a,
            Print #a,
            Print #a,
            Print #a,
            'Print #a,
            'If rs3("inv_type") = "EX" Or rs3("inv_type") = "EE" Or rs3("inv_type") = "EM" Then
                   ' Print #a, Space(30) & Chr(14) + Chr(27) + "E" + "EXPORT INVOICE" + Chr(27) + "F"; Space(20) & Chr(14) + Chr(27) + "E" + "EXPORT INVOICE" + Chr(27) + "F"
                    'Print #a,
                    'Print #a,
                    'Print #a,
                    'Print #a,
                    'Print #a,
                    'Print #a,
                    'Print #a,
                    'Print #a,
                    'Print #a,
                    'Print #a, Space(17) & Chr(27) & "E" & Padr(rs4("slname"), 55, " ") & Space(2) & Padr(Format(Val(Right(rs2("inv_no"), 8)), "#0000"), 8, " ") & Chr(27) & "F"; Space(44) + Chr(27) & "E" & Padr(rs4("slname"), 55, " ") & Padr(Format(Val(Right(rs2("inv_no"), 8)), "#0000"), 8, " ") & Chr(27) & "F"
            'Else
                   Print #a, Space(25) & Space(55) & Space(15) & Padr(Format(Val(Right(rs2("invono"), 8)), "#0000"), 8, " "); Space(47) + Space(55) & Space(18) & Padr(Format(Val(Right(rs2("invono"), 8)), "#0000"), 8, " ")
                   Print #a, Space(25) & Chr(27) & "E" & Padr(rs4("slname"), 55, " ") & Chr(27) & "F" & Space(15) & Space(8); Space(48) + Chr(27) & "E" & Padr(rs4("slname"), 55, " ") & Chr(27) & "F" & Space(18)
           ' End If
            'If rs3("inv_type") = "EX" Or rs3("inv_type") = "EE" Or rs3("inv_type") = "EM" Then
             '   Print #a, Space(25) & Padr(rs4("add1"), 45, " ") & Space(14); Space(39) + Space(27) & Padr(rs4("add1"), 45, " ") & Space(27) & Padr(Format(rs2("DELIVERY_DT"), "DD/MM/YY"), 8, " ")
              '  Print #a, Space(25) & Padr(rs4("add2"), 45, " ") & Space(24) & Padl(rs2("ptime"), 8, " ") & Space(2) & Padr(Format(rs2("DELIVERY_DT"), "DD/MM/YY"), 8, " "); Space(38) + Padr(rs4("add2"), 45, " ") '& Space(27) & Padr(Format(rs2("DELIVERY_DT"), "DD/MM/YY"), 8, " ") '& Padl(rs2("ptime"), 8, " ") ' & Space(2) & Padr(Format(rs2("DELIVERY_DT"), "DD/MM/YY"), 8, " ")
               ' Print #a, Space(25) & Space(45) & Space(24) & Space(8) & Space(2) & Space(8) & Space(38) + Space(45) & Space(27) & Padl(rs2("ptime"), 8, " ") ' & Padr(Format(rs2("DELIVERY_DT"), "DD/MM/YY"), 8, " ")
            'Else
                Print #a, Space(25) & Padr(rs4("add2"), 45, " ") & Space(24) & Space(0) & Padr(Format(rs2("DELIVERY_DT"), "DD/MM/YY"), 8, " "); Space(49) + Padr(rs4("add2"), 45, " ") & Space(26) & Padr(Format(rs2("DELIVERY_DT"), "DD/MM/YY"), 8, " ")  '& Padl(rs2("ptime"), 8, " ") ' & Space(2) & Padr(Format(rs2("DELIVERY_DT"), "DD/MM/YY"), 8, " ")
                Print #a, Space(25) & Space(45) & Space(24) & Padl(rs2("ptime"), 8, " ") & Space(2) & Space(8) & Space(38) + Space(45) & Space(27) & Padl(rs2("ptime"), 8, " ") ' & Padr(Format(rs2("DELIVERY_DT"), "DD/MM/YY"), 8, " ")
            'End If
            Print #a, Space(25) & Padr(rs4("city") & IIf(IsNull(rs4("pin")), " ", IIf(rs4("PIN") = "", " ", "-" & rs4("pin"))), 50, " "); Space(76) + Padr(rs4("city") & IIf(IsNull(rs4("pin")), " ", IIf(rs4("PIN") = "", " ", "-" & rs4("pin"))), 50, " ")
            If rs4("PHONE1") = "" Then
                Print #a, Space(83) & Padr(rs2("DESPTO"), 25, " "); Space(42) + Padr(rs2("DESPTO"), 25, " ")
                Print #a, Space(25) & "R.C.No :" & IIf(IsNull(rs2("rc_no")), Space(23), Padr(rs2("RC_NO"), 23, " ")) & Space(5) & "TIN No. : " & Padr(rs4("tinno"), 20, " ") & Space(48 + 11); "R.C.No :" & IIf(IsNull(rs2("rc_no")), Space(23), Padr(rs2("RC_NO"), 23, " ")) & Space(5) & "TIN No. : " & Padr(rs4("tinno"), 20, " ") ' & Space(22) & Space(18) & Padr(Format(rs2("date"), "DD/MM/YY"), 8, " ")  '& Space(2) & Padr(Format(rs2("date"), "DD/MM/YY"), 8, " ")
            Else
                Print #a, Space(25) & "PH.NO   :" & IIf(IsNull(rs4("PHONE1")), Space(33), Padr(rs4("phone1"), 33, " ")) & Space(10) & Space(8) & Space(9) & Padr(Format(rs2("date"), "DD/MM/YY"), 8, " "); Space(49) & "PH.NO   :" & Padr(rs4("phone1"), 33, " ") & Space(10) & Space(7) & Space(12) & Padr(Format(rs2("date"), "DD/MM/YY"), 8, " ")
                ''Print #a, Space(25) & Space(69) & Padl(rs2("rtime"), 8, " ") & Space(43) & Space(77) & Padl(rs2("rtime"), 8, " ")   ' & Space(2) & Padr(Format(rs2("date"), "DD/MM/YY"), 8, " ")
                'Print #a, Space(25) & "R.C.No :" & IIf(IsNull(rs2("rc_no")), Space(23), Padr(rs2("RC_NO"), 23, " ")) & Space(5) & "TIN No. : " & Padr(rs4("tinno"), 20, " ") & Space(3) & Padl(rs2("rtime"), 8, " ") & Space(48) & "R.C.No :" & IIf(IsNull(rs2("rc_no")), Space(23), Padr(rs2("RC_NO"), 23, " ")) & Space(5) & "TIN No. : " & Padr(rs4("tinno"), 20, " ") & Space(6) & Padl(rs2("rtime"), 8, " ")   ' & Space(2) & Padr(Format(rs2("date"), "DD/MM/YY"), 8, " ")
                Print #a, Space(25) & "TIN No. : " & Padr(rs4("tinno"), 20, " ") & Space(39) & Padl(rs2("rtime"), 8, " ") & Space(49) & "TIN No. : " & Padr(rs4("tinno"), 20, " ") & Space(41) & Padl(rs2("rtime"), 8, " ")
                Print #a,
            End If

        crdate = rs2("cr_days")
        crdate1 = DateAdd("d", crdate, rs2("date"))
        ''Print #a, Space(25) & "R.C.No :" & IIf(IsNull(rs2("rc_no")), Space(23), Padr(rs2("RC_NO"), 23, " ")) & Space(5) & "TIN No. : " & Padr(rs4("tinno"), 20, " ") & Space(48 + 11); "R.C.No :" & IIf(IsNull(rs2("rc_no")), Space(23), Padr(rs2("RC_NO"), 23, " ")) & Space(5) & "TIN No. : " & Padr(rs4("tinno"), 20, " ") ' & Space(22) & Space(18) & Padr(Format(rs2("date"), "DD/MM/YY"), 8, " ")  '& Space(2) & Padr(Format(rs2("date"), "DD/MM/YY"), 8, " ")
        descrip = rs3("description")
        
        Set rs3 = New Recordset
        'rs3.Open "select distinct a.product_code,b.description,sum(a.packs) as packs,sum(a.nett_kgs) as nett_kgs,sum(a.value) as value,sum(a.rate_ex) as rate_ex,d.lot_code,b.pack_type,(d.case_rate) as case_rate ,d.packchrg_wt,B.PRODUCT_TYPE  from ig_invdt a,ig_product b,ig_bodt d,IG_BOHD E where D.BO_NO=E.BO_NO AND D.BO_TYPE=E.BO_TYPE " & _
        '"AND D.DIVCODE=E.DIVCODE AND A.DIVCODE=D.DIVCODE and a.invsno = d.sl_no AND a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(u, 1, 2)) & "' and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & rs2("inv_no") & "' and a.inv_no=E.INV_no and a.inv_type=E.INV_type " & _
        '"and a.product_code=d.product_code group by a.product_code,b.description,lot_code,b.pack_type,d.packchrg_wt,case_rate,B.PRODUCT_TYPE ORDER BY A.product_code", cnn, adOpenStatic 'correct
       rs3.Open " select distinct a.prod_code,b.scrdesc as description,sum(a.Qty) as nett_kgs,sum(a.amount) as value,sum(a.rate) as rate_ex,B.scrTYP  from ig_winvdt a,ig_scraptype b where " & _
                " a.divcode=b.divcode AND a.divcode='" & divcode & "' and  a.prod_code=b.scrtyp and a.invono='" & rs2("invono") & "'" & _
                " group by a.prod_code,b.scrdesc,B.scrtyp ORDER BY A.prod_code", Cnn, adOpenStatic

        'Set rsb = New Recordset
        'rsb.Open "select distinct a.product_code,b.description,sum(a.packs) as packs,sum(a.nett_kgs) as nett_kgs,sum(a.value) as value,sum(a.rate_ex) as rate_ex,d.lot_code,b.pack_type,sum(d.case_rate) as case_rate,a.invsno from ig_invdt a,ig_product b,ig_bodt d,IG_BOHD E where D.BO_NO=E.BO_NO AND D.BO_TYPE=E.BO_TYPE AND " & _
        '" D.DIVCODE=E.DIVCODE AND A.DIVCODE=D.DIVCODE AND a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(u, 1, 2)) & "'  and  a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & rs2("inv_no") & "' and a.inv_no=E.INV_no and a.inv_type=E.INV_type and a.product_code=d.product_code AND A.NETT_KGS=D.NETT_KGS  group by a.product_code,b.description,lot_code,b.pack_type,d.packchrg_wt,a.invsno ORDER BY A.product_code", cnn, adOpenStatic ''correct bt douct
        
        'Set kk = New Recordset
        'kk.Open "select distinct a.description from ig_packtype a,ig_packnos b where a.pack_type=b.pack_type and b.product_code='" & rsb("product_code") & "'", cnn, adOpenStatic'correct bt dount
        Print #a,
        Print #a,
        C1 = 0
        Do While Not rs3.EOF
            rate1 = Val(rs3!rate_ex)
            sno = sno + 1
            V = 0
            V = rs3("VALUE")
            'Print #a,
            'Print #a,
            Print #a, Space(2) & Padr(rs3("description"), 45, " ") & Space(0) & Padl(" ", 4, " ") & Space(5) & Padl(INF(rs3("nett_kgs"), 3), 8, " ") & Space(2) & Padl(INF(rs3("rate_ex"), 2), 12, " ") & Space(7) + Space(2 + 5) & Padl(INF(rs3("value"), 2), 14, " "); Space(23) + Padr(rs3("description"), 45, " ") & Space(0) & Padl(" ", 4, " ") & Space(5) & Padl(INF(rs3("nett_kgs"), 3), 8, " ") & Space(2) & Padl(INF(rs3("rate_ex"), 2), 12, " ") & Space(4) + Space(2 + 5) & Padl(INF(rs3("value"), 2), 14, " ")
            C1 = C1 + 1
            'Print #a, Space(2) & Padr(" ", 35, " ") & Padl(kk("description"), 15, " ") & Space(5) & Padl(" ", 8, " ") & Space(2) & Padl(" ", 12, " ") & Space(7) + Space(2 + 5) & Padl(" ", 14, " "); Space(23) + Padr(" ", 34, " ") & Padl(kk("description"), 15, " ") & Space(5) & Padl(" ", 8, " ") & Space(2) & Padl(" ", 12, " ") & Space(4) + Space(2 + 5) & Padl(" ", 14, " ")''corrct dt dou
'            Print #a,
'            For c = 29 To 34
'              Print #a,
'            Next
'            'delivery at
'             Print #a,
'             Print #a, Space(13) & Padr(rs2("cons_add1"), 45, " ") & Space(24) & Space(0) & Padr(" ", 8, " "); Space(48) + Padr(rs2("cons_add1"), 45, " ")
'             Print #a, Space(13) & Padr(rs2("cons_add2"), 45, " ") & Space(24) & Space(0) & Padr(" ", 8, " "); Space(48) + Padr(rs2("cons_add2"), 45, " ")
'             Print #a, Space(13) & Padr(rs2("cons_add3"), 45, " ") & Space(24) & Space(0) & Padr(" ", 8, " "); Space(48) + Padr(rs2("cons_add3"), 45, " ")
'             Print #a, Space(13) & Padr(rs2("cons_add4"), 45, " ") & Space(24) & Space(0) & Padr(" ", 8, " "); Space(48) + Padr(rs2("cons_add4"), 45, " ")
             
               
     'Set rsd = New Recordset
     'rsd.Open "select distinct a.product_code,b.description,sum(a.packs) as packs,sum(a.nett_kgs) as nett_kgs,sum(a.value) as value,sum(a.rate_ex) as rate_ex,b.pack_type,(d.case_rate) as case_rate ,d.packchrg_wt from ig_invdt a,ig_product b,ig_bodt d,IG_BOHD E where D.BO_NO=E.BO_NO AND D.BO_TYPE=E.BO_TYPE " & _
      '        "AND D.DIVCODE=E.DIVCODE AND A.DIVCODE=D.DIVCODE AND a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(u, 1, 2)) & "' and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & rs2("inv_no") & "' and a.inv_no=E.INV_no and a.inv_type=E.INV_type and a.product_code=d.product_code  group by a.product_code,b.description,lot_code,b.pack_type,d.packchrg_wt,case_rate ORDER BY A.product_code", cnn, adOpenStatic

    ' Do While Not rsd.EOF
             
          '  If rs5.State = adStateOpen Then rs5.Close
           ' Set rs5 = New Recordset
           ' rs5.Open "select distinct a.product_code,b.spack_no,b.epack_no,b.lot_code as ldesc,b.pack_year  from ig_packnos a,ig_bodt b where a.product_code=b.product_code and a.packno_code=b.packno_code" & _
            '    " and a.pack_type=b.pack_type and a.lot_code=b.lot_code and a.divcode=b.divcode " & _
             '   " and a.pack_no>=spack_no and a.pack_no<=epack_no and  bo_no='" & rs2("BO_no") & "' and a.product_code='" & rsd("product_code") & "'", cnn, adOpenStatic, adLockBatchOptimistic

            'pack_no = " "
            'rs5.MoveFirst
            'LOT_DES = " "
            'GG = 1
            'LOT_DESC = ""
            'While Not rs5.EOF
             '   If pack_no = " " Then
              '      If rs5("spack_no") = rs5("epack_no") Then
               '         pack_no = CStr(rs5("spack_no"))
                '    ElseIf rs5("spack_no") <> rs5("epack_no") Then
                 '       pack_no = CStr(rs5("spack_no")) & "-" & CStr(rs5("epack_no"))
                  '  End If
                'Else
                 '   If CStr(rs5("spack_no")) = rs5("epack_no") Then
                  '      pack_no = pack_no & "," & CStr(rs5("spack_no"))
                   ' ElseIf rs5("spack_no") <> rs5("epack_no") Then
                    '    pack_no = pack_no & "," & CStr(rs5("spack_no")) & "-" & CStr(rs5("epack_no"))
                    'End If
                'End If
                
                'If rs5("ldesc") <> LOT_DES Then
                 '   If GG = 1 Then
                  '      LOT_DESC = rs5("ldesc")
                   ' Else
                    '    LOT_DESC = LOT_DESC + " , " + rs5("ldesc")
                    'End If
                    'LOT_DES = rs5("LDESC")
                'End If
                'GG = GG + 1
                'rs5.MoveNext
             'Wend
             'pack_no1 = Mid$(pack_no, 1, 60)
             'pack_no2 = Mid$(pack_no, 61, 120)
             'pack_no3 = Mid$(pack_no, 121, 180)
             'pack_no4 = Mid$(pack_no, 181, 240)
             'pack_no5 = Mid$(pack_no, 241, 300)
             'pack_no6 = Mid$(pack_no, 301, 360)
             'pack_no7 = Mid$(pack_no, 361, 420)
             'tcnt = 0
            ' Print #a, ' Space(15) & Padr(LOT_DESC, 60, " "); Space(68) & Padr(LOT_DESC, 60, " ")
             'If Len(pack_no1) > 0 Then
              '  tcnt = tcnt + 1
               '  Print #a, Space(15) & Padr(Trim(CStr(pack_no1)), 61, " "); Space(67) + Padr(Trim(CStr(pack_no1)), 61, " ")
             'End If
             'If Len(pack_no2) > 0 Then
              '  tcnt = tcnt + 1
               ' Print #a, Space(10) & Padr(Trim(CStr(pack_no2)), 61, " "); Space(67) + Padr(Trim(CStr(pack_no2)), 61, " ")
             'End If
             'If Len(pack_no3) > 0 Then
              '  tcnt = tcnt + 1
              '  Print #a, Space(10) & Padr(Trim(CStr(pack_no3)), 61, " "); Space(67) + Padr(Trim(CStr(pack_no3)), 61, " ")
            ' End If
             'If Len(pack_no4) > 0 Then
              '  tcnt = tcnt + 1
               ' Print #a, Space(10) & Padr(Trim(CStr(pack_no4)), 61, " "); Space(67) + Padr(Trim(CStr(pack_no4)), 61, " ")
             'End If
             'If Len(pack_no5) > 0 Then
              '  tcnt = tcnt + 1
               ' Print #a, Space(10) & Padr(Trim(CStr(pack_no5)), 61, " "); Space(67) + Padr(Trim(CStr(pack_no5)), 61, " ")
             'End If
             'If Len(pack_no6) > 0 Then
              '  tcnt = tcnt + 1
               ' Print #a, Space(10) & Padr(Trim(CStr(pack_no6)), 61, " "); Space(67) + Padr(Trim(CStr(pack_no6)), 61, " ")
             'End If
             'If Len(pack_no7) > 0 Then
              '  tcnt = tcnt + 1
               ' Print #a, Space(10) & Padr(Trim(CStr(pack_no7)), 61, " "); Space(67) + Padr(Trim(CStr(pack_no7)), 61, " ")
             'End If
             
             'Print #a,
             'Print #a,
             'Print #a,
             'Print #a,
            'tcnt = tcnt + 4
            ' If tcnt + 3 < 60 Then
             '    v = tnct + 3
              '   For i = v To 3
               '    Print #a,
               '  Next
             'End If
            ' rsd.MoveNext
            ' Loop
            
            'Print #a,
            'Print #a, Space(91) & Padl(INF(rs3("value"), 2), 14, " "); Space(111) + Padl(INF(rs3("value"), 2), 14, " ")
           ' Set UOMRS = New Recordset
           ' UOMRS.Open "SELECT pack_type,DESCRIPTION FROM IG_PACKTYPE WHERE PACK_TYPE='" & rs3!pack_type & "'", cnn, adOpenStatic, adLockBatchOptimistic
           ' UOMRS.MoveFirst
            
            Set commodity = New Recordset
            commodity.Open "SELECT scrdesc as DESCRIPTION FROM IG_scrapTYPE WHERE scrtyp='" & rs3("scrtyp") & "' ", Cnn, adOpenStatic
            commodity.MoveFirst

            'UNT = UOMRS("description")
           ' If rs5.State = adStateOpen Then rs5.Close
            'Set rs5 = New Recordset
             'rs5.Open "select distinct a.product_code,b.description,l.description as ldesc,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,a.aed_per,a.aed_amt,a.value,a.rate_ex,1 as rate_units,d.bo_type,d.bo_no,spack_no,epack_no,packno_code,a.invsno from ig_invdt a,ig_product b,ig_bodt d,ig_bohd e,ig_lot l where l.lot_code = d.lot_code and e.bo_type=d.bo_type and e.bo_no=d.bo_no and e.divcode=a.divcode and" & _
             '" e.inv_no=a.inv_no and e.inv_type=a.inv_type and A.divcode=b.divcode AND A.PRODUCT_CODE=B.PRODUCT_CODE AND A.divcode=D.divcode AND A.PRODUCT_CODE=D.PRODUCT_CODE AND A.CONT_TYPE=D.CONT_TYPE AND A.CONT_NO=D.CONT_NO and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(u, 1, 2)) & "' and a.inv_no between '" & Trim(Mid(v, 1, 8)) & "' and '" & Trim(Mid(W, 1, 8)) & "'and a.divcode=b.divcode and " & _
             '" a.product_code=b.product_code and a.product_code='" & rs3("product_code") & "' and a.invsno=d.sl_no" & _
             '" and a.invno='" & rs2("invno") & "' and d.packchrg_wt=" & rs3("packchrg_wt") & " ", cnn, adOpenStatic, adLockBatchOptimistic

            'pack_no = " "
            tot1 = tot1 + rs3!value
            rs3.MoveNext
            ci = ci + 1
           ' rsb.MoveNext
        Loop
            'Print #a,
            If C1 < 5 Then
            For ty = C1 To 5
            Print #a,
            Next
            End If
            'For c = 29 To 34
            'Print #a,
            'Next
            'delivery at
             Print #a,
             Print #a,
             Print #a, Space(13) & Padr(rs2("cons_add1"), 45, " ") & Space(24) & Space(0) & Padr(" ", 8, " "); Space(48) + Padr(rs2("cons_add1"), 45, " ")
             Print #a, Space(13) & Padr(rs2("cons_add2"), 45, " ") & Space(24) & Space(0) & Padr(" ", 8, " "); Space(48) + Padr(rs2("cons_add2"), 45, " ")
             Print #a, Space(13) & Padr(rs2("cons_add3"), 45, " ") & Space(24) & Space(0) & Padr(" ", 8, " "); Space(48) + Padr(rs2("cons_add3"), 45, " ")
             Print #a, Space(13) & Padr(rs2("cons_add4"), 45, " ") & Space(24) & Space(0) & Padr(" ", 8, " "); Space(48) + Padr(rs2("cons_add4"), 45, " ")
             
             Print #a,
             Print #a,
             Print #a,
             Print #a,
             'Print #a,
             
             tcnt = tcnt + 4
             If tcnt + 3 < 60 Then
                 V = tnct + 3
                 For I = V To 3
                   Print #a,
                 Next
             End If
            
            'Print #a,
            'Print #a, Space(91) & Padl(INF(rs3("value"), 2), 14, " "); Space(111) + Padl(INF(rs3("value"), 2), 14, " ")
           Print #a, Space(91) & Padl(INF(tot1, 2), 14, " "); Space(111) + Padl(INF(tot1, 2), 14, " ")
        t1 = 0
        If ci <= 3 Then 'starting if for 1 to 3 items edited on 08-09-2005
        If sno = 1 Then
            Print #a,
        End If
        If sno = 2 Then
            
        End If
        Else
        If sno = 4 Then
     Print #a,
     Print #a,
     End If
        End If 'Closing if for items ranging 1 to 3 on 08-09-2005
    
    'If rsnot.RecordCount > 0 Then
      
   'Else
        Print #a, Space(18) & Padr(" ", 15, " ") & Space(14) & Space(5) & "           " & Space(2) & Padl(INF(rs2("bed_amt"), 2), 14, " "); Space(60) + Padr(" ", 15, " ") & Space(14) & Space(5) & "           " & Space(2) & Padl(INF(rs2("bed_amt"), 2), 14, " ")
        Print #a, Space(18) & Space(12) & Space(22) & Space(5) & "           " & Space(2) & Padl(INF(rs2("aed_amt"), 2), 14, " "); Space(20) + Space(12) & Space(22) & Space(5) & "           " & Space(2) & Padl(INF(rs2("aed_amt"), 2), 14, " ")
   'End If
        Print #a,
       ' Print #a,
             Set rs = New Recordset
             'rs.Open "select distinct d.tax_per,d.lsc_per,c.vehicle_no AS VEHICLE,PRE_TIME,REM_TIME,a.PONO,a.PODATE," & _
                     " a.bed_amt,a.aed_amt,a.cess_amt,a.tax_Amt,a.lsc_Amt,a.rnd_off,total_Amt,c.ordrefno," & _
                     " c.ordredate,a.entdate,a.charity,A.REMARKS  from ig_invhd A,ig_bohd c,ig_invdt d where " & _
                     " a.inv_no='" & rs2(0) & "' and a.date='" & Format(rs2("DATE"), "yyyy/mm/dd") & "' " & _
                     " AND a.INV_TYPE='" & rs2("inv_type") & "' and a.inv_no=d.inv_no" & _
                     " and a.inv_type=d.inv_type  and a.divcode=d.divcode  and" & _
                     " a.divcode=c.divcode and a.bo_no=c.bo_no and a.inv_no=c.inv_no and a.cust_code=c.cust_code and a.divcode=d.divcode", cnn, adOpenStatic
            rs.Open "select distinct PREP_TIME,REM_TIME," & _
                     " a.bed_amt,a.aed_amt,a.cess_amt,a.tax,D.ST_PER,a.totalAmt" & _
                     " from ig_winvhd A,ig_winvdt d where " & _
                     " a.invono='" & rs2("invono") & "' and a.invdt='" & Format(rs2("DATE"), "yyyy/mm/dd") & "' " & _
                     " AND  a.invono=d.invono" & _
                     " and a.divcode=d.divcode ", Cnn, adOpenStatic

             x = Num_To_Word(Round(rs("totalamt"), 0))
             tot3 = tot1 + rs!bed_amt + rs!aed_amt + rs!cess_amt + rs!Tax
             tot1 = tot1 + rs("bed_amt") + IIf(IsNull(rs("AED_AMT")), 0, rs("AED_AMT")) + rs("cess_amt")
             'Print #a,
            ' If rsnot.RecordCount > 0 Then
                    Print #a, Space(30) & Padr(" ", 40, " ") & Space(2) & Padl(" ", 5, " ") & " " & Space(13) & Padl(INF(rs("cess_amt"), 2), 14, " "); Space(45) + Padr(" ", 40, " ") & Space(7) & Padl(" ", 5, " ") & " " & Space(13) & Padl(INF(rs("cess_amt"), 2), 14, " ")
                  
                    Print #a, Space(91) & Padl(INF(tot1, 2), 14, " "); Space(111) + Padl(INF(tot1, 2), 14, " ")
                    If rs("tax") <> Empty And rs("tax") <> "0" Then
                        Print #a,
                        Print #a, Space(72) & Padl(rs("st_per") & "%", 6, " ") & Space(6 + 7) & Padl(INF(rs("tax"), 2), 14, " "); Space(92) + Padl(rs("st_per") & "%", 6, " ") & Space(6 + 7) & Padl(INF(rs("tax"), 2), 14, " ")
                    Else
                        Print #a,
                    End If
                    Print #a, Space(91) & Space(14); Space(111) + Space(14)
                    Print #a, Space(91) '& IIf(IsNull(rs2("INS_AMT")), " ", Padl(INF(rs2("INS_AMT"), 2), 14, " ")); Space(111) + IIf(IsNull(rs2("INS_AMT")), " ", Padl(INF(rs2("INS_AMT"), 2), 14, " "))
                    
            'Else
                   ' Print #a, Space(20) & Space(40) & Space(2) & Space(15) & "%          " & Space(3) & Padl(INF(rs("cess_amt"), 2), 14, " "); Space(50) & Space(40) & Space(2) & Space(5) & "%          " & Space(3) & Padl(INF(rs("cess_amt"), 2), 14, " ")
                    'Print #a, Space(91) & Padl(INF(tot1, 2), 14, " "); Space(111) + Padl(INF(tot1, 2), 14, " ")
                    'If rs("tax") <> Empty And rs("tax") <> "0" Then
                       ' Print #a, Space(72) & Padl(rs("tax_per") & "%", 6, " ") & Space(6 + 7) & Padl(INF(rs("tax_amt"), 2), 14, " "); Space(92) + Padl(rs("tax_per") & "%", 6, " ") & Space(6 + 7) & Padl(INF(rs("tax_amt"), 2), 14, " ")
                    'Else
                     '   Print #a,
                    'End If
           ' End If'
             Print #a,
             Print #a,
             Print #a,
             Print #a, Space(25) & Padr(" ", 15, " ") & Space(51) & Chr(27) + "E" & Padl(INF(rs("totalamt"), 2), 14, " ") & Chr(27) + "F"; Space(45) & Padr(" ", 15, " ") & Space(47) & Chr(27) + "E" & Padl(INF(rs("totalamt"), 2), 14, " ") & Chr(27) + "F"
             Print #a, Space(25) & Padr(lorr, 15, " ") & Space(51) & Padl(" ", 14, " "); Space(45) & Padr(lorr, 15, " ") & Space(51) & Padl(" ", 14, " ")
             Print #a, Space(91)
             Print #a, Space(85)
             aa = "": b = 0:
             ' *** Total Invoice Value in Words and ***
             ' *** Triming more than one space      ***
             Print #a,
             'Print #a,
             'Print #a,
             Print #a, Space(26) + Padr(Trim(Mid$(Num_To_Word(CStr(rs("totalamt"))), 8, Len(Num_To_Word(CStr(rs("totalamt")))))), 65, " "); Space(65) + Padr(Trim(Mid$(Num_To_Word(CStr(rs("totalamt"))), 8, Len(Num_To_Word(CStr(rs("totalamt")))))), 65, " ")
             Print #a,
            ' If rs("remarks") <> "" Or rs("remarks") <> Null Then
                Print #a, 'Space(20) & Padr(" ", 75, " "); Space(20) + Padr(rs("REMARKS"), 75, " ")
             'End If
             Print #a,
             Print #a, Space(74)
            ' If rs("tax_per") <> Empty And rs("tax_per") <> "0" Then
               ' *** Total AED & BED amt in Words ***
                ' x = IIf(rs!bed_amt + rs!aed_amt = 0, " ", Replace(Num_To_Word(Round(rs!bed_amt + rs!aed_amt, 0)), "  ", " "))
                 'x = Replace(x, "RUPEES ", "")
                 'If Len(x) > 40 Then
                  '  If Mid(x, 40, 1) = " " Or Mid(x, 41, 1) = " " Then
                   '     Print #a, Space(10) & Padr(Mid(x, 1, 40), 40, " "); Space(20) + Padr(Mid(x, 1, 40), 40, " ")
                    '    Print #a, Padr(Mid(x, 41, Len(x)), 40, " "); Space(20) + Padr(Mid(x, 41, Len(x)), 40, " ")
                    'Else
                     '   aa = Right(x, 8)
                      '  For j = 1 To 8
                       '     If Mid(aa, j, 1) = " " Then
                        '        Exit For
                         '   End If
                        'Next j
                        'B = 40 - 8 + (j - 1)
                        'Print #a, Space(10) & Padr(Mid(x, 1, B), 40, " "); Space(20) + Padr(Mid(x, 1, B), 40, " ")
                        'Print #a, Padr(Mid(x, B + 1, Len(x)), 40, " "); Space(20) + Padr(Mid(x, B + 1, Len(x)), 40, " ")
                    'End If
                'ElseIf Len(x) > 0 Then
                 '     End If
                'If Len(x) = 0 Then
                 '       Print #a, Space(10) & "Nil"
                'End If
             
             'Else
                       
                    'x = rs("remarks")
                            
                'If Len(x) > 70 Then
                   ' If Mid(x, 70, 1) = " " Or Mid(x, 71, 1) = " " Then
                       ' Print #a, 'Space(10) & Padr(Mid(x, 1, 70), 70, " "); Space(20) + Padr(Mid(x, 1, 70), 70, " ")
                        'Print #a, 'Space(10) & Padr(Mid(x, 71, Len(x)), 70, " "); Space(20) + Padr(Mid(x, 71, Len(x)), 70, " ")
                    'Else
                     '   aa = Right(x, 8)
                      '  For j = 1 To 8
                       '     If Mid(aa, j, 1) = " " Then
                        '        Exit For
                         '   End If
                        'n ext j
                        'B = 80 - 8 + (j - 1)
                        'Print #a, Space(10) & Padr(Mid(x, 1, B), 70, " "); Space(20) + Padr(Mid(x, 1, B), 70, " ")
                        'Print #a, Space(10) & Padr(Mid(x, B + 1, Len(x)), 70, " "); Space(20) + Padr(Mid(x, B + 1, Len(x)), 70, " ")
                    'End If
                'ElseIf Len(x) > 0 Then
                        Print #a, ' Space(10) & Padr(Mid(x, 1, Len(x)), 70, " "); Space(20) + Padr(Mid(x, 1, Len(x)), 70, " ")
                'End If
            'End If
             Print #a,
             Print #a,
             Print #a,
             Print #a,
             Print #a,
    rs2.MoveNext
Print #a, Chr(18)
Print #a, Chr(12) '
Loop

 a = FreeFile
    Open "C:\PPINV.BAT" For Output As #a
    Print #a, "CD\"
    Print #a, "C:"
    Print #a, "CD\"
    Print #a, "type PPINV.TXT> PRN"
    Close
    RPTV.txtfile = "C:\PPINV.TXT"
    RPTV.Batfile = "C:\PPINV.BAT"
    Screen.MousePointer = 0
er1:
    If Err.Number = 3021 Then
        MsgBox "Please enter the family details for this employee", vbInformation, head
        Close
    End If

End Sub

Public Sub Inv_PrePrintFormNEW1(invno As String)
'Dim totvalue2, totvalue1 As Double
Dim rs3 As New Recordset
Set Cnn = New Connection
Cnn.Open connectstring
'Set rs1 = New Recordset
'SqlStr = ""
'SqlStr = SqlStr + Chr(13) & "select distinct a.inv_no,isnull(e.description,'') invtypedesc, a.date,a.cust_code,a.rem_time,a.lr_no,isnull(a.rnd_off,0) as rnd_off,b.invsno,isnull(b.packs,0) as packs,isnull(b.nett_kgs,0) as nett_kgs,isnull(b.rate_ex,0) as rate_kgs,isnull(b.tax_amt,0) as tax_amt,isnull(b.bed_amt,0) as bed_amt,"
'SqlStr = SqlStr + Chr(13) & "isnull(b.educess_amt,0) as educess_amt , isnull(b.hscess_amt,0) as hscess_amt, b.Product_code, d.Description, c.slname, c.add1, c.add2, c.add3, c.city, c.Pin, c.State, c.tinno, c.tindt,isnull(a.cons_add1,'') dadd1,isnull(a.cons_add2,'') dadd2,"
'SqlStr = SqlStr + Chr(13) & "isnull(a.cons_add3,'') dadd3,isnull(a.cons_add4,'') dadd4,isnull(a.vehicle_no,'') vehicleno"
'SqlStr = SqlStr + Chr(13) & "from ig_invhd a,ig_invdt b,fa_slmas c,ig_product d,ig_invtype e  where a.cust_code=c.slcode and b.product_code=d.product_code and"
'SqlStr = SqlStr + Chr(13) & "a.divcode=b.divcode and a.inv_no=b.inv_no and e.divcode=a.divcode and e.inv_type=a.inv_type and a.divcode='" & divcode & "' and a.inv_no = " & INVNO & " order by b.invsno"
'rs1.Open SqlStr, cnn, adOpenStatic
'rs1.Open "select distinct a.inv_no,right(a.prep_time,8)as ptime,right(a.rem_time,8)as rtime,a.prep_time,a.rem_time,a.credit_day,a.pay_mode," & _
         " a.cess_amt,a.del_date,a.invdt as date,a.party_code as cust_code,a.bed_amt,a.aed_amt,a.tax as tax_amt,a.totalamt,b.slname " & _
         " a.cons_add1,a.cons_add2,a.cons_add3,a.cons_add4,isnull(a.lr_number,'') as lr_no,a.lrdate as lr_date,isnull(a.prep_time,' ') ptime,isnull(a.rem_time,' ') rtime,isnull(a.vehicleno,'') as vehicle_no,A.PREp_TIME,A.REM_TIME,A.DEL_Date  " & _
         " from ig_winvhd a,fa_slmas b,ig_area c,ig_area d  where a.divcode='" & divcode & "' and a.invono = '" & INVNO & "' and b.areacode *=d.area_code and a.party_code=b.slcode order by a.invono", cnn, adOpenStatic
 Set rs1 = New Recordset
 'rs1.Open "select distinct a.tax, from ig_winvhd a,fa_slmas c,ig_invtype d where a.divcode = d.divcode and a.inv_type=d.inv_type and c.slcode=a.party_code and a.divcode = '" & divcode & "' and a.invono = '" & INVNO & "'", cnn, adOpenKeyset, adLockReadOnly
 rs1.Open "select distinct a.divcode,a.inv_type,a.invono,a.invdt,a.party_code,a.party_name,a.lr_number,a.rem_time,a.matl_value,a.bed_amt,a.aed_amt,a.tax,a.sc_amt,a.totalamt,a.vehicleno,a.edu_cessamt,a.cess_amt,c.slname,c.slcode,c.add1,c.add2,c.add3,c.city,c.pin,c.state,c.country,c.tinno,c.tindt,d.description from ig_winvhd a,fa_slmas c,ig_invtype d where a.divcode = d.divcode and a.inv_type=d.inv_type and c.slcode=a.party_code and a.divcode = '" & divcode & "' and a.invono = '" & invno & "'", Cnn, adOpenKeyset, adLockReadOnly
If rs1.EOF = True Then
    MsgBox "No Records found for selected Invoice Number", vbInformation, head
    Exit Sub
End If
'SqlStr = ""
'SqlStr = SqlStr + Chr(13) & "select sum(tax_amt) as tax_amt from ig_invdt where inv_no = " & INVNO & " "
'Set rs2 = New Recordset
'rs2.Open SqlStr, cnn, adOpenStatic
If rs1.RecordCount = 0 Then
    MsgBox "No Record Found", vbInformation, head
    Exit Sub
End If

'If rs3.State = 1 Then rs3.Close
 '   rs3.Open " select isnull(sum(isnull(educess_amt,0)),0) as educess_amt , isnull(sum(isnull(hscess_amt,0)),0) as hscess_amt,isnull(sum(isnull(bed_amt,0)),0) as bed_amt,isnull(bed_per,0) bedper,isnull(educess_per,0)educessper,isnull(hscess_per,0)hscessper,isnull(tax_per,0) taxper from ig_invdt where divcode='" & divcode & "' and inv_no ='" & INVNO & "' group by isnull(bed_per,0),isnull(educess_per,0),isnull(hscess_per,0),isnull(tax_per,0) ", cnn, adOpenKeyset, adLockReadOnly
'Do While Not rs1
   
pagecount = 0
sp = 0
TotValue = 0
totvalue1 = 0
totvalue2 = 0
a = FreeFile
Close
    'Open "c:\ppinvoice.txt" For Output As #a
     Open KALFOLDERDATA & "\ppinvoice.TXT" For Output As #a
    Print #a, Space(20) & Padr(rs1!Description, 30, " ")
    For I = 2 To 14
        
        Print #a,
    Next I
    Print #a, Space(5) & Padr("", 45, " ") & Space(14) & Padl(Mid(rs1!invono, 3, Len(rs1!invono)), 10, " ")
    Print #a, Space(5) & Padr("M/S " & rs1!slname, 45, " ")
    Print #a, Space(5) & Padr(rs1!Add1, 45, " ") & Space(14) & Padl(Format(rs1!INVDT, "dd/mm/yy"), 10, " ")
    Print #a, Space(5) & Padr(rs1!Add2, 45, " ")
    Print #a, Space(5) & Padr(rs1!CITY, 45, " ") & Space(14) & Padl(Format(rs1!INVDT, "dd/mm/yy"), 10, " ")
    Print #a, Space(5) & Padr(rs1!Pin, 45, " ")
    'Print #a, Space(5) & Padr(rs1!State, 45, " ") & Space(14) & Padl(Format(rs1!rem_time, "hh:mm;ss"), 10, " ")
    Print #a, Space(5) & Padr(rs1!State, 45, " ") & Space(14) & Padl(" ", 10, " ")
    Print #a, Space(5) & Space(10) & Padl(rs1!TINNO, 10, " ") & Space(6) & Padl(Format(rs1!tindt, "dd/mm/yy"), 8, " ")
    Print #a,
    Print #a,
    Print #a,
    Print #a,
    l = 0
    
   Set rs2 = New Recordset
   
       'rs2.Open "select * from ig_winvdt a,ig_scraptype b where a.prod_code=b.scrtyp and a.divcode = '" & divcode & "' and a.invono = '" & INVNO & "'", cnn, adOpenKeyset, adLockReadOnly
  rs2.Open "select distinct b.invsno,b.prod_desc,b.Prod_code,b.rate,b.qty,b.Amount,b.Bed_per,b.Bed_amt,B.aed_per,b.aed_amt,b.totalamt,b.edu_cessper,cess_per,d.scrtyp,d.uom,e.description from ig_winvdt b,ig_scraptype d,ig_invtype e where b.inv_type=e.inv_type and  b.prod_code=d.scrtyp  and b.invono = '" & invno & "' and b.divcode = '" & divcode & "'", Cnn, adOpenKeyset, adLockReadOnly
  'rs2.Open "select distinct a.invono,a.invdt,a.party_name,a.Carr_code,a.Lr_Number,a.Rem_time,a.Bed_Amt,a.matl_value,a.Aed_amt,a.Tax,a.sc_amt,a.Edu_CessAmt,a.Cess_amt,d.scrtyp,d.uom from ig_winvdt a,ig_scraptype d,ig_invtype e where a.inv_type=e.inv_type and a.invono=b.invono and a.inv_type=b.inv_type and a.divcode = b.divcode and b.prod_code=d.scrtyp  and c.slcode=a.party_code and a.invono = '" & rs1("invono") & "' and a.divcode = '" & divcode & "'", cnn, adOpenKeyset, adLockReadOnly
  Do While Not rs2.EOF
        Print #a, Space(5) & Padl(rs2!INVSNO, 4, " ") & Space(2) & Padr(rs2!Prod_desc, 30, " ") & Space(1) & Padl(" ", 4, " ") & Space(1) & Padl(INF(Val(rs2("qty")), 2), 10, " ") & Space(1) & Padl(Val(INF(rs2("Rate"), 2)), 8, " ") & Space(5) & Padl(Val(INF(rs2("Amount"), 2)), 15, " ")
        l = l + 1
        'TotValue = TotValue + (Val(rs1!Nett_Kgs) * Val(rs1!rate_kgs))
        TotValue = TotValue + Val(rs2("Amount"))
        'rs1.MoveNext
        rs2.MoveNext
    Loop
    For I = l To 17
        Print #a,
    Next I
 
    Print #a, Space(69) & Padl(INF(TotValue, 2), 17, " ")
    'Print #a, Space(5) & Padr(rs1!dadd1, 20, " ") & Space(38) & Padr(IIf(rs2!BED_Per > 0, rs2!BED_Per & "%", ""), 5, " ") & Space(3) & Padl(Format(rs2!bed_amt, "#.00"), 15, " ")
    'Print #a, Space(5) & Padr(" ", 20, " ") & Space(38) & Padr(IIf(rs1!BED_Per > 0, rs1!BED_Per & "%", ""), 5, " ") & Space(3) & Padl(Format(rs1!bed_amt, "#.00"), 15, " ")
    Print #a, Space(5) & Padr(" ", 20, " ") & Space(38) & Padr(" ", 5, " ") & Space(3) & Padl(Format(rs1!bed_amt, "#.00"), 15, " ")
    Print #a, Space(5) & Padr(" ", 20, " ")
    Print #a, Space(5) & Padr(" ", 20, " ") & Space(38) & Padr(" ", 5, " ") & Space(3) & Padl(Format(rs1!edu_cessamt, "#.00"), 15, " ")
    'Print #a, Space(5) & Padr(rs1!dadd4, 20, " ")
    'Print #a, Space(5) & Padr(rs1!dadd4, 20, " ") & Space(38) & Padr(IIf(rs3!HSCESSPER > 0, "@" & rs3!HSCESSPER & "%", ""), 5, " ") & Space(3) & Padl(Format(rs3!HSCESS_AMT, "#.00"), 15, " ")
    Print #a, Space(5) & Padr(" ", 20, " ") & Space(38) & Padr(" ", 5, " ") & Space(3) & Padl(" ", 15, " ")
    totvalue1 = TotValue + Val(rs1!bed_amt) + Val(rs1!edu_cessamt)
    Print #a,
    Print #a, Space(3) & Space(20) & Space(40) & Space(5) & Space(1) & Padl(Format(totvalue1, "#.00"), 15, " ")
    Print #a,
    'Print #a, Space(3) & Padr("Vehicle No : " & rs1!vehicleno, 20, " ") & Space(38) & Padr(IIf(rs3!taxPER > 0, rs3!taxPER & "%", ""), 5, " ") & Space(3) & Padl(Format(RS2!tax_Amt, "#.00"), 15, " ")
    Print #a, Space(3) & Padr(" ", 20, " ") & Space(38) & Padr(IIf(rs1!Tax > 0, rs1!Tax & "%", ""), 5, " ") & Space(3) '& Padl(Format(rs1!tax, "#.00"), 15, " ")
    Print #a,
    'Print #a, Space(69) & Padl(Format(rs1!rnd_off, "#.00"), 17, " ")
    'totvalue2 = totvalue1 + Val(rs2!tax_Amt) + Val(rs1!rnd_off)
    totvalue2 = totvalue1 + Val(rs1!Tax)
    'Print #a,
    Print #a, Space(69) & Padl(Format(totvalue2, "#.00"), 17, " ")
    Print #a,
    'Print #a,
    If Len(Num_To_Word(rs1!edu_cessamt)) > 6 Then
        Print #a, Space(20) & Padr(Num_To_Word(rs1!edu_cessamt), 49, " ") & Space(1) & Padl(rs1!lr_number, 14, "")
    Else
        Print #a, Space(69) & Space(1) & Padl(rs1!lr_number, 14, "")
    End If
    
    If Len(Num_To_Word(Val(totvalue2))) >= 64 Then
        Print #a, Space(20) & Mid(Num_To_Word(Val(totvalue2)), 1, 64) & "-"
        Print #a, Space(4) & Mid(Num_To_Word(Val(totvalue2)), 60, Len(Num_To_Word(Val(totvalue2)))) & Space(1) & Padl(rs1!VehicleNo, 20, "")
    Else
        Print #a, Space(20) & Num_To_Word(Val(totvalue2))
        Print #a, Space(40) & Padl(rs1!VehicleNo, 20, "")
    End If
'
    Print #a, Chr(12)
Close #a
'Open "c:\ppinvoice.bat" For Output As #a
'Print #a, "cd\"
'Print #a, "c:"
'Print #a, "type ppinvoice.txt>prn"
'Close #a
'Set REP = New Report.ReportView
'REP.txtfile = "c:\ppinvoice.txt"
'REP.Batfile = "c:\ppinvoice.bat"
a = FreeFile
Call KALBATPROCESS("ppinvoice")
End Sub
