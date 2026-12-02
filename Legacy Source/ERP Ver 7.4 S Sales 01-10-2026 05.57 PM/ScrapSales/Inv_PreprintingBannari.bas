Attribute VB_Name = "Inv_PreprintBannari"
Public Sub Inv_PrePrintFormNEW(U As String, V As String)
On Error Resume Next
Set Cnn = New Connection
Cnn.Open connectstring

Set RPTV = New Report.ReportView
Close
Close #a
a = FreeFile
'Open "C:\WSINV.TXT" For Output As #a
 Open KALFOLDERDATA & "\WSINV.TXT" For Output As #a
SR = CStr(pdate) + Space(2)

    Set RS2 = New Recordset
   
     RS2.Open " SELECT  distinct a.INVoNO,a.invdt,c.slname,c.slcode,c.add1,c.add2,c.add3,c.pin,c.city,c.TINNO,d.NAME, " & _
        " bb.PROD_CODE, a.VEHICLENO,bb.CESS_PER ,a.CESS_AMT,a.MATL_VALUE,e.scrdesc,bb.QTY, " & _
        " bb.RATE, bb.AMOUNT,a.BED_AMT,a.AED_AMT,a.TAX," & _
        " a.roundoff,bb.st_PER,bb.tcs_per,A.tcs_amt,a.TOTALAMT, c.TINNO,c.cgst, " & _
        " e.uom as packtype,bb.EDU_CESSPER,bb.EDU_CESSAMT,A.EDUCESS_TCSAMT,A.HSCESS_TCSAMT,bb.EDUCESS_TCSPER," & _
        " bb.HSCESS_TCSPER FROM IG_wINVHD a,IG_wINVDT bb,FA_SLMAS c,IG_AREA d,ig_scraptype e " & _
        " Where a.divcode = bb.divcode And a.INV_TYPE = bb.INV_TYPE And a.INVONO = bb.INVONO And a.PARTY_CODE = c.slcode " & _
        " AND a.DESPATCH_TO=d.AREA_CODE AND bb.PROD_CODE=e.scrtyp AND bb.PROD_CODE=e.scrtyp AND" & _
        " e.divcode = bb.divcode " & _
        " and a.divcode='" & divcode & "' and a.inv_type='" & V & "' and a.invono ='" & U & "'order by a.invono", Cnn, adOpenStatic
 
    If Not RS2.EOF Then
            'Print #a,
            Print #a, Space(68) & Chr(27) & Chr(87) & "1" + Padr("SCRAP SALES", 20, "") & Chr(27) & Chr(87) & "0"
            Print #a,
            Print #a, Space(72) & Chr(27) + "E" & Padr(Format(Val(Right(RS2("INVoNO"), 6)), "#0000"), 6, " ") & Chr(27) & "F"
            Print #a, Space(72) & Chr(27) + "E" & Padr(Format(RS2("invdt"), "DD/MM/YY"), 10, " ") & Chr(27) & "F"
            Print #a,
            Print #a, Space(13) & Chr(27) & "E" & Padr(RS2("slcode"), 47, " ") & Chr(27) & "F"
            Print #a, Space(13) & Chr(27) & "E" & Padr(RS2("slname"), 47, " ") & Chr(27) & "F" + Space(10) & Padr(RS2("Name"), 20, " ")
            Print #a, Space(13) & Padr(RS2("add1"), 45, " ")
            Print #a, Space(13) & Padr(RS2("add2"), 45, " ")
            Print #a, Space(13) & Padr(RS2("city") & IIf(IsNull(RS2("pin")), " ", IIf(RS2("PIN") = "", " ", "-" & RS2("pin"))), 50, " ")
            Print #a, Space(13) & Padr(RS2("tinno"), 25, " ") & Padr(RS2("cgst"), 25, " ")
            Print #a,
            Print #a,
            Print #a,
            sno1 = 1
            pack = 0
            Kgs = 0
            value = 0
            Do While Not RS2.EOF
'                rate1 = (RS2("Rate") / 100)
            rate1 = RS2("Rate")
                Print #a, Space(1) + CENTRE(sno1, 3, " ") + Space(1) + Padr(Trim(RS2("prod_code")), 6, " ") + Space(1) + Padr(Trim(RS2("scrdesc")), 20, " "); Space(1) + Padr(Trim(RS2("packtype")), 7, " ") + Space(1) + Padl((""), 6, " ") + Space(8) + Padl(Trim(Format(RS2("Qty"), "#.000")), 12, " ") + Space(2) + Padl(Trim(INF(rate1, 2)), 8, " ") + Space(1) + Padl(Trim(INF(RS2("Amount"), 2)), 12, " ")
                sno1 = sno1 + 1
                'pack = pack + rs2("packs")
                Kgs = Kgs + RS2("Qty")
                value = value + RS2("Amount")
                RS2.MoveNext
            Loop
            RS2.MoveFirst
            
   For sno1 = sno1 To 22
        Print #a,
        sno1 = sno1 + 1
    Next
    'Print #a,
    Print #a, Space(38) & Padl("", 10, " ") & Space(7) & Padl(Format(Kgs, "#.000"), 12, " ")
    Print #a,
    Print #a, Space(76) & Padl(INF(value, 2), 15, " ")
    'If rs2("fwd_chrg") <> Empty And rs2("fwd_chrg") <> "0" Then
   '     Print #a, Space(14) + Padr(rs2("Name"), 20, " ") & Space(1) + "PACKING MATERIAL COST xxxxxxxx         " + Space(5) + Padl(INF(rs2("fwd_chrg"), 2), 12, " ")
   ' Else
        Print #a, Space(14) + Padr(RS2("Name"), 25, " ")
   ' End If
    Print #a, Space(14) + Padr(RS2("vehicleno"), 20, " ")
    If RS2("cess_per") <> Empty And RS2("cess_per") <> "0" Then
         Print #a, Space(56) & Padl(RS2("cess_per") & "%", 6, " ") & Space(15) & Padl(INF(RS2("cess_amt"), 2), 14, " ")
    Else
         Print #a,
    End If
    If RS2("tax") <> Empty And RS2("tax") <> "0" Then
        Print #a, Space(56) & "XXXXXX" & " TNVAT  " & Padl(RS2("st_per") & "%", 5, " ") & Space(2) & Padl(INF(RS2("tax"), 2), 14, " ")
    Else
        Print #a,
    End If
    Print #a,
    If RS2("tcs_per") <> Empty And RS2("tcs_per") <> "0" Then
        Print #a, Space(69) & Padl(RS2("tcs_per") & "%", 6, " ") & Space(2) & Padl(INF(RS2("tcs_amt"), 2), 14, " ")
    Else
        Print #a,
    End If
    If RS2("EDUCESS_TCSamt") <> Empty And RS2("EDUCESS_TCSamt") <> "0" Then
        Print #a, Space(50) & "EC @" & Padl(RS2("EDUCESS_TCSPER") & "%", 6, " ") & " on TCS " & Space(9) & Padl(INF(RS2("EDUCESS_TCSAMT"), 2), 14, " ")
    Else
        Print #a,
    End If
    If RS2("HSCESS_TCSamt") <> Empty And RS2("HSCESS_TCSamt") <> "0" Then
        Print #a, Space(50) & "HS @" & Padl(RS2("HSCESS_TCSPER") & "%", 6, " ") & " on TCS " & Space(9) & Padl(INF(RS2("HSCESS_TCSAMT"), 2), 14, " ")
    Else
        Print #a,
    End If
    Print #a,
    Print #a, Space(10) + Chr(15) + Chr(27) + "E" + Padr(Trim(Mid$(Num_To_Word(CStr(RS2("totalamt"))), 8, Len(Num_To_Word(CStr(RS2("totalamt")))))), 104, " ") + Chr(18) + Space(8) + Padl(INF(RS2("totalamt"), 2), 12, " ") + Chr(27) + "F"
    Print #a, Chr(12)
    End If
    Close #a
'    a = FreeFile
'    Open "C:\WSINV.BAT" For Output As #a
'Print #a, "CD\"
'Print #a, "C:"
'Print #a, "CD\"
'Print #a, "type WSINV.TXT> PRN"
'Close
'RPTV.txtfile = "C:\WSINV.TXT"
'RPTV.Batfile = "C:\WSINV.BAT"
a = FreeFile
Call KALBATPROCESS("WSINV")
er1:
    If Err.Number = 3021 Then
        'MsgBox "Please enter the family details for this employee", vbInformation, head
        Close
    End If
                                                                                                                 
End Sub
Public Sub WasteInv_PrePrintForm1(U As String, V As String, W As String)
On Error Resume Next
Dim va As Integer
Dim Desc1 As String
Dim Desc2 As String
Dim Pos As Integer
Dim rs As New Recordset
Dim rs1 As Recordset
Dim RS2 As Recordset
Dim rs6 As Recordset
Dim rs3 As Recordset
Dim rs4 As Recordset
Dim rs5 As Recordset
Dim RSS As Recordset
Dim uu As Recordset
Dim HHAD As String
Dim cnt As Integer
Dim memtax As String
Dim rup1 As String
Dim rup2 As String
Dim rup3 As String
Dim rup4 As String
Dim X As String
Dim rate As Double
Dim p1 As String
Dim P2 As String
Dim P3 As String
Dim P4 As String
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
Dim pinvtype As String
Dim per As String
Dim ii As Integer
Dim str, str1, str2, str3, str4 As String
Dim pp, pp1, pp2, pp3, pp4 As String
Dim k, n As Integer
Dim sno1 As Integer
Dim rem_packs(3) As String

per = Right(Trim(U), 2)
Set RS2 = New Recordset
             
RS2.Open "select distinct a.inv_no,A.DATE,it.inv_type, ISNULL(IT.DESCRIPTION,'') PINVTYPE, a.cr_days,a.pay_mode,a.cess_amt,a.educess_amt,a.pla_bed,a.pla_aed,a.delivery_dt,a.despatch_to,a.bo_no,isnull(a.freight,0) as freight,isnull(a.ins_amt,0) AS INS ,a.cex_inv_no,a.date,a.cust_code,a.matl_value,isnull(a.charity,0) AS CHARITY,a.bed_amt,a.aed_amt,a.tax_amt,a.lsc_amt,a.total_amt,b.slname,isnull(b.cgst,0) as cgst,b.cgstdt,b.add1,isnull(b.add2,'') as add2,isnull(b.add3,'') as add3,isnull(c.name,'')as  city, " & _
        "a.cons_add1,a.cons_add2,a.cons_add3,a.cons_add4,isnull(a.lr_no,'') as lr_no,a.lr_date,isnull(a.pre_time,' ') ptime,isnull(a.rem_time,' ') rtime,a.vehicle_no,a.pla_no,a.rg23a_no,a.rg23c_no,a.rnd_off,isnull(a.cess_per,0) cp,isnull(a.ins_per,0) ip,a.inv_type,a.vehicle_no,isnull(C.NAME,' ') despto,e.ordrefno,e.ordredate,d.name,RND_OFF,isnull(a.brok_code,'') brcode,n.BED_NOTIFY ,B.rc_no,A.PRE_TIME,A.REM_TIME,A.DELIVERY_DT,A.INS_AMT,isnull(a.fwd_chrg,0) as packing_chrg  " & _
        " from ig_Rinvhd a,IG_INVTYPE IT,fa_slmas b,ig_area c,ig_area d ,ig_Rbohd e, ig_notify n where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & Trim(Mid(V, 1, 8)) & "' and '" & Trim(Mid(W, 1, 8)) & "' and IT.INV_TYPE=A.INV_TYPE AND a.cust_code=b.slcode and b.areacode *=d.area_code and a.despatch_to *=c.area_code and a.inv_no*=e.inv_no and a.inv_type*=e.inv_type and a.CEX_INV_TYPE *= n.NOTIFY_CODE AND a.divcode=it.divcode order by a.inv_no", Cnn, adOpenStatic
    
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
'Open "C:\WSINV.TXT" For Output As #a
Open KALFOLDERDATA & "\WSINV.TXT" For Output As #a
SR = CStr(pdate) + Space(2)
pg1 = 1
va = 1
k = 0
cnt = 0
Ct = 0
sno1 = 1
Set rs1 = New Recordset
rs1.Open "select divname,add1,add2,isnull(add3,'') as add3,city,rc_no,pincode,phone1,fax,isnull(tngst,'') as tngst,isnull(tngstdt,'') as tngstdt,isnull(cgst,'') as cgst,isnull(cgstdt,'') as cgstdt ,ce_code,range,range_addr1,range_addr2,range_addr3,division,isNull(division_addr1,'') as division_addr1,isNull(division_addr2,'') as division_addr2,isnull(division_addr3,'') as division_addr3,collectorate,pincode from pp_divmas where divcode='" & divcode & "'", Cnn, adOpenStatic
    
Do While Not RS2.EOF
    tot1 = 0
    tot2 = 0
    tot3 = 0
    
    Set rs4 = New Recordset
    rs4.Open "select slcode,slname,add1,add2,isnull(add3,'') as add3,city,pin,isnull(tngst,'') as tngst,isnull(tngstdt,'') as tngstdt, isnull(ecc,' ') as ecc,isnull(cgst,'')as cgst,isnull(cgstdt,'') as cgstdt,rc_no,phone1,TINNO from fa_slmas where slcode='" & RS2("cust_code") & "'", Cnn, adOpenStatic
        
    Set uu = New Recordset
    uu.Open "select add1,add2,city from ig_deladd  where slcode='" & rs4("slcode") & "'", Cnn, adOpenStatic
                 
    Set rs3 = New Recordset
    rs3.Open "select distinct a.product_code,b.description,a.cont_no,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,ISNULL(a.aed_per,0) AS aed_per,a.aed_amt,a.value,a.rate_ex,0 AS rate_units,a.tax_per,a.tax_amt,a.lsc_per,a.lsc_amt,isnull(b.bundle_wt,1) as bundle," & _
            "a.inv_type,E.DESCRIPTION AS NAME,ISNULL(A.RATE_Ex,0) AS RATE_KG from ig_Rinvdt a,ig_Rproduct b,ig_bodt d,IG_PRODUCTTYPE E where a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "'  and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("inv_no") & "' AND E.PRODUCT_TYPE=B.PRODUCT_TYPE", Cnn, adOpenStatic, adLockBatchOptimistic
           
    Dim IR As Integer
    IR = 0
    Sno = 0
        
    Set rsc = New Recordset
    rsc.Open "select name,lr_no,isnull(b.rnd_off,0) as round ,isnull(total_amt,0) as total from ig_carrier a,ig_Rinvhd b where a.carrier_code=b.carrier_code and b.inv_no='" & RS2("inv_no") & "'", Cnn
    Set RSNOT = New Recordset
    RSNOT.Open "select DISTINCT a.bed_notify,a.aed_notify,b.cone_wt,b.tariffhead,c.description type,c.bed_per,c.aed_per,c.cess_per,c.educess_per,d.lsc_per,d.tax_per,e.description from ig_notify a," & _
            "ig_Rproduct b,ig_producttype c,ig_Rinvdt d ,ig_tax e where d.inv_no= '" & RS2(0) & "' and d.inv_type='" & RS2("inv_type") & "' and b.product_code = d.product_code and b.product_type *= c.product_type and a.product_cat *= c.product_cat and d.divcode = '" & divcode & "' and b.ltax_code*=e.tax_code and  d.divcode=b.divcode and b.divcode='" & divcode & "'", Cnn, adOpenStatic

    If RS2!InvType = "W1" Then
'        pinvtype = "LOCAL WSALES"
    ElseIf rs1!InvType = "W2" Then
        pinvtype = "INTER ST.WSALES"
    End If
    
    If Not rsc.EOF Then car = rsc(0)
            Print #a,
            Print #a,
            Print #a,
            'Print #a,
            Print #a,
            Print #a,
            Print #a,
            Print #a,
            If divcode <> "02" Then
                Print #a,
            End If
            Print #a,
            Print #a,
            Print #a,
            Print #a, Space(66) & Chr(27) + "E" + Padr(pinvtype & "", 15, " ") + Chr(27) + "F"
            'Print #a,
            Print #a, Space(12) & Space(0) & Chr(27) & Chr(87) & "1" & Padr(Format(Val(Right(RS2("inv_no"), 6)), "#0000"), 6, " ") & Chr(27) & Chr(87) & "0" & Space(48) & Chr(27) & Chr(87) & "1" & Padr(Format(RS2("date"), "DD/MM/YY"), 10, " ") & Chr(27) & Chr(87) + "0"
            'Print #a, Space(11) & Chr(27) + "E" + Padr(Format(Val(Right(RS2("inv_no"), 6)), "#0000"), 6, " ") & Space(45) & Padr(Format(RS2("Date"), "DD/MM/YY"), 10, " ")  '& Space(38) & Padr(pinvtype & "", 15, " ") + Chr(27) + "F"
            Print #a,
            Print #a, Space(10) & Chr(27) & "E" & Padr(rs4("slname"), 47, " ") & Chr(27) & "F" & Space(5) & Padr(RS2("LR_no"), 10, " ") ' & Space(7) & Padr(Format(rs2("DELIVERY_DT"), "DD/MM/YY"), 8, " ") '& Padr(rs2("orderno"), 10, " ") & Space(1) & Padr(Format(rs2("orderdate"), "dd/mm/yy"), 8, " ")
            k = 21
            If rs4("ADD1") <> " " Then
                Print #a, Space(10) & Padr(rs4("add1"), 45, " ")
                k = k + 1
            End If
            If rs4("ADD2") <> " " Then
                Print #a, Space(10) & Padr(rs4("add2"), 45, " ")
                k = k + 1
            End If
            If rs4("CITY") <> " " Then
               Print #a, Space(10) & Padr(RS2("city") & IIf(IsNull(rs4("pin")), " ", IIf(rs4("PIN") = "", " ", "-" & rs4("pin"))), 50, " ") '& Padr(Rss("name"), 20, " ") '& Space(0); Padr(rs2("name"), 12, " ")
               k = k + 1
            End If
            Name1 = ""
           If rsc.RecordCount > 0 Then
                Name1 = RSS("name")
            End If
            If vecno = " " Then
               vecno = " "
            End If
            
            If k = 20 Then
               Print #a, 'Space(10) & Padr(" ", 53, " ") & Padr(Name, 25, " ") + Space(1) + Padr(vecno, 15, " ")
               k = k + 3
            End If
            
            If k = 21 Then
               Print #a, 'Space(10) & Padr(" ", 53, " ") & Padr(Name, 25, " ") + Space(1) + Padr(vecno, 15, " ")
               k = k + 2
            End If
            If k = 22 Then
               Print #a, 'Space(10) & Padr(" ", 53, " ") & Padr(Name, 25, " ") + Space(1) + Padr(vecno, 15, " ")
               k = k + 1
            End If
        'Print #a, Space(33) + Space(20) & Padr(Name, 25, " ") + Space(1) + Padr(vecno, 15, " ")
        Print #a, Space(10) + "TIN No:" + Padr(rs4("tinno"), 15, " ")
'        Print #a,
        'Print #a,
        Print #a,
        Print #a, Space(67) + "1.00"
        k = k + 5
        crdate = RS2("cr_days")
        crdate1 = DateAdd("d", crdate, RS2("date"))
        
        descrip = rs3("description")
        Set rs3 = New Recordset
     
    
    'Dim AgRs As Recordset
    'Set AgRs = New Recordset
    'AgRs.Open "Select ISNULL(Abbr,'') as Abbr from FA_SlMAs where SlCode='" & Invoice.txtfields(8).Text & "'", cnn, adOpenStatic
    'If Not AgRs.EOF Then VAgentAbbr = AgRs(0).value
   
    'Print #a, Space(5) & Padl(RS1("divname"), 53, " ") & Space(12) & VAgentAbbr
    

    
'    If rs3("inv_type") = "EX" Or rs3("inv_type") = "EE" Or rs3("inv_type") = "EM" Or rs3("inv_type") = "DX" Then
'        Print #a, Space(30) & Chr(18) & Chr(14) + Chr(27) + "E" + "EXPORT INVOICE" + Chr(27) + "F" + Chr(18)
'        Print #a, Space(10) & Chr(27) & Padr(rs4("slname"), 55, " ") & Chr(27) & "F"
'    Else
'        Print #a,
'        Print #a, Space(10) & Chr(27) & "E" & Padr(rs4("slname"), 45, " ") & Space(5) & vDeliAtHead & Chr(27) & "F"
'    End If
'
'    Print #a, Space(10) & Padr(rs4("add1"), 35, " ") & Space(5) & Padr(vDeli1, 25, " ") & Space(1) & Padr(" ", 10, " ") & Space(1) & Padr(Format(" ", "dd/mm/yy"), 8, " ")
'    If rs3("inv_type") = "EX" Or rs3("inv_type") = "EE" Or rs3("inv_type") = "EM" Or rs3("inv_type") = "DX" Then
'        Print #a, Space(10) & Padr(rs4("add2"), 35, " ") & Space(5) & Padr(vDeli2, 25, " ") '& Padr(rs2("LR_no"), 10, " ") & Space(1) & Padr(Format(rs2("DELIVERY_DT"), "DD/MM/YY"), 8, " ")
'    Else
'        Print #a, Space(10) & Padr(rs4("add2"), 35, " ") & Space(5) & Padr(vDeli2, 25, " ") '& Padr(rs2("LR_no"), 10, " ") & Space(1) & Padr(Format(rs2("DELIVERY_DT"), "DD/MM/YY"), 8, " ")
'    End If
'
'    Print #a, Space(10) & Padr(RS2("city") & IIf(IsNull(rs4("pin")), " ", IIf(rs4("PIN") = "", " ", "-" & rs4("pin"))), 30, " ") & Space(10) & Padr(vDeli3, 20, " ") 'Padr(rs2("VEHICLE_NO"), 12, " ")
'
'    If IIf(IsNull(rs4("PHONE1")), "", rs4("PHONE1")) <> "" Then
'        Print #a, Space(10) & Padr(IIf(IsNull(rs4("phone1")), " ", rs4("phone1")), 35, " ") & Space(5) & Padr(vDeli4, 25, " ") '& Space(8) & Padr(rs2("DESPTO"), 25, " ")
'    End If
'
'
'    If Not (IsNull(rs4("TINNO") & " ")) Then
'        Print #a, Space(10) & "TIN NO:" & Padr(rs4("TINNO"), 15, " ");
'    Else
'        Print #a, Space(10) & Space(15);
'    End If
'
'    If Len(rs4("cgst")) > 0 Then
'        Print #a, " CST:" & Padr(rs4("cgst"), 15, " ");
'    Else
'        Print #a, Space(18);
'    End If
'
'    Print #a, Space(1) & Padr(vDeli4, 35, " ")
'
'
'    Print #a,
'    Print #a, 'Space(63) & Padl(INF(rs3("RATE_KG"), 2), 8, " ")
'    descrip = rs3("description")
'    Set rs5 = New Recordset
    Set rs3 = New Recordset

    rs3.Open "select distinct a.product_code,b.description,isnull(b.pack_wt,0) pack_wt,b.finishing,b.kcs,a.packs,a.nett_kgs,a.value,sum(a.rate_ex)/count(a.rate_ex) as rate_ex,b.pack_type,B.PRODUCT_TYPE,a.Inv_Type  from ig_Rinvdt a,ig_Rproduct b,ig_Rbodt d,ig_Rbohd E where D.BO_NO=E.BO_NO AND D.BO_TYPE=E.BO_TYPE " & _
            "AND D.DIVCODE=E.DIVCODE AND A.DIVCODE=D.DIVCODE and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("inv_no") & "' " & _
            "and a.product_code=d.product_code group by a.product_code,b.description,isnull(b.pack_wt,0),b.pack_type,B.PRODUCT_TYPE,a.Inv_Type,a.packs,a.nett_kgs,a.value,b.finishing,b.kcs ORDER BY A.product_code", Cnn, adOpenStatic
        
    Set rsb = New Recordset
    rsb.Open "select distinct a.product_code,b.description,sum(a.packs) as packs,sum(a.nett_kgs) as nett_kgs,sum(a.value) as value,sum(a.rate_ex)/count(*) as rate_ex,b.pack_type,a.invsno from ig_Rinvdt a,ig_Rproduct b,ig_Rbodt d,ig_Rbohd E where D.BO_NO=E.BO_NO AND D.BO_TYPE=E.BO_TYPE AND " & _
            " D.DIVCODE=E.DIVCODE AND A.DIVCODE=D.DIVCODE AND a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "'  and  a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("inv_no") & "' and a.inv_no=E.INV_no and a.inv_type=E.INV_type and a.product_code=d.product_code group by a.product_code,b.description,b.pack_type,a.invsno ORDER BY A.product_code,INVSNO", Cnn, adOpenStatic
    
    Do While Not rs3.EOF
        
            Set UOMRS = New Recordset
            UOMRS.Open "SELECT DESCRIPTION FROM IG_PACKTYPE WHERE PACK_TYPE='" & rs3!pack_type & "'", Cnn, adOpenStatic, adLockBatchOptimistic
            UOMRS.MoveFirst
            UNT = UCase(Trim(UOMRS("description")))
            
         '   FINISH = UCase(rs3("finishing"))
        '    kcstype = UCase(Trim(rs3("kcs")))
       '     Str = UCase(Trim(rs3("description")))
'            If (FINISH = "CO" Or FINISH = "CH" Or FINISH = "CP") And (kcstype = "CO") Then
'                     mstrno = InStr(Str, " ")
'                     mstr = Mid(Str, 1, mstrno - 1)
'                     Str = mstr + " COTTON COMBED"
'                     fintype = "CONE YARN"
'            ElseIf (FINISH = "CO" Or FINISH = "CH" Or FINISH = "CP") And (kcstype = "KA") Then
'                     mstrno = InStr(Str, " ")
'                     mstr = Mid(Str, 1, mstrno - 1)
'                     Str = mstr + " COTTON KARDED"
'                     fintype = "CONE YARN"
'                Else
'                     fintype = "COTTON COMBED"
'            End If
'            If FINISH = "DC" Or FINISH = "SC" Then
'                     mstrno = InStr(Str, " ")
'                     mstr = Mid(Str, 1, mstrno - 1)
'                     Str = mstr + " HANK YARN IN"
'                     fintype = "CROSS REEL"
'            End If
'            If FINISH = "DP" Or FINISH = "SP" Then
'                     mstrno = InStr(Str, " ")
'                     mstr = Mid(Str, 1, mstrno - 1)
'                     Str = mstr + " HANK YARN IN"
'                     fintype = "PLAIN REEL"
'            End If
            Set rsd = New Recordset
            rsd.Open "select distinct a.product_code,b.description,a.packs as packs, a.nett_kgs as nett_kgs, a.value as value, a.rate_ex as rate_ex,b.pack_type from ig_Rinvdt a,ig_Rproduct b,ig_Rbodt d,IG_RBOHD E where D.BO_NO=E.BO_NO AND D.BO_TYPE=E.BO_TYPE " & _
                "AND D.DIVCODE=E.DIVCODE AND A.DIVCODE=D.DIVCODE AND a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("inv_no") & "' and a.inv_no=E.INV_no and a.inv_type=E.INV_type and a.product_code=d.product_code", Cnn, adOpenStatic
 
             I = 0
             Do While Not rsd.EOF
            
                 Set rs5 = New Recordset
                 rs5.Open "select distinct a.product_code,isnull(b.spack_no,'') as spack_no,isnull(b.epack_no,'') as epack_no,b.lot_code as ldesc  from ig_Rpacknos a,ig_Rbodt b,IG_RBOHD C where a.product_code=b.product_code and a.packno_code=b.packno_code" & _
                    " and a.pack_type=b.pack_type and a.lot_code=b.lot_code and a.divcode=b.divcode AND C.BO_NO=B.BO_NO AND C.BO_TYPE=B.BO_TYPE AND C.DIVCODE=B.DIVCODE AND" & _
                    "  a.pack_no>=spack_no and a.pack_no<=epack_no and  INV_no='" & RS2("inv_no") & "' and a.product_code='" & rsd("product_code") & "' AND B.BO_TYPE='" & Left(U, 2) & "'   order by b.lot_code", Cnn, adOpenStatic
                pack_no = " "
                rs5.MoveFirst
         
                 lot_Des = ""
                 lot_desc = ""
                 GG = 1
                 ii = 1
                rs5.MoveFirst
                
            While Not rs5.EOF
            
                Set rs6 = New Recordset
                rs6.Open "select distinct a.product_code,isnull(b.spack_no,'') as spack_no,isnull(b.epack_no,'') as epack_no,b.lot_code as ldesc  from ig_Rpacknos a,ig_Rbodt b,IG_RBOHD C where a.product_code=b.product_code and a.packno_code=b.packno_code " & _
                    "and b.spack_no='" & rs5("spack_no") & "' and a.pack_type=b.pack_type and a.lot_code=b.lot_code and a.divcode=b.divcode AND C.BO_NO=B.BO_NO AND C.BO_TYPE=B.BO_TYPE AND C.DIVCODE=B.DIVCODE AND" & _
                    "  a.pack_no>=spack_no and a.pack_no<=epack_no and  INV_no='" & RS2("inv_no") & "' and a.product_code='" & rsd("product_code") & "' AND B.BO_TYPE='" & Left(U, 2) & "'   order by b.lot_code", Cnn, adOpenStatic

                Do While Not rs6.EOF
                    p1 = CStr(rs6("spack_no")) + "-" + CStr(rs6("epack_no"))
                    I = I + 1
                    rs6.MoveNext
                Loop

                If I = 1 Then
                    ''pack_no = P1
                    SU_PACK_NO = p1
                End If

                If I = 2 Then
''                    pack_no1 = P1
                      SU_PACK_NO1 = p1
                End If
                If I = 3 Then
                    ''pack_no2 = P1
                    SU_PACK_NO2 = p1
                End If
                If I = 4 Then
''                    pack_no3 = P1
                      SU_PACK_NO3 = p1
                End If
                rs5.MoveNext
            Wend

             rsd.MoveNext
       Loop
            
            Set UOMRS = New Recordset
            UOMRS.Open "SELECT DESCRIPTION FROM IG_PACKTYPE WHERE PACK_TYPE='" & rs3!pack_type & "'", Cnn, adOpenStatic, adLockBatchOptimistic
            UOMRS.MoveFirst
             
            rate = Val(rs3!rate_ex & "")
            Sno = Sno + 1
            v1 = 0
            v1 = rs3("VALUE") + RS2("CHARITY")
            If Sno = 1 Then
                tdesc = ds
            End If
            If Sno = 2 Then
                tdesc = ds1
            End If
            If Sno = 3 Then
                tdesc = ds2
            End If
            If Sno = 4 Then
                tdesc = ds3
            End If
            
            Desc1 = "": Desc2 = "": Pos = 0
            Pos = InStr(InStr(1, Trim(rs3("descriPtion")), " ") + 1, Trim(rs3("description")), " ")
            Desc1 = rs3("descriPtion")
            Desc2 = rs3("descriPtion")
            
            If Len(Desc1) > 0 Then
                str1 = Mid(Desc1, 1, 20)
                Print #a, Space(5) + Padr(sno1, 3, " ") + Space(1) + Padr(Trim(str1), 20, " ");
             Else
                Print #a, Space(5) + Padr(sno1, 3, " ") + Space(1) + Padr(Trim(Desc2), 20, " ");
                Desc2 = ""
             End If
                        
                   
            Print #a, Space(13) + Padl(rs3("packs"), 6, " ") & Space(0);
             
            If Sno = 1 Then
              'Print #a, Space(8); '& Padr(SU_PACK_NO, 11, " ");
            End If

            If Sno = 2 Then
              'Print #a, Space(8); '& Padr(SU_PACK_NO1, 11, " ");
            End If

            If Sno = 3 Then
             ' Print #a, Space(8); '& Padr(SU_PACK_NO2, 11, " ");
            End If

            If Sno = 4 Then
              'Print #a, Space(8); '& Padr(SU_PACK_NO3, 11, " ");
            End If
                         
             'Print #a, Space(1) + Padl(rs3("pack_wt"), 8, " ") + Space(1) + Padl(INF(rs3("nett_kgs"), 3), 10, " ") & Space(1) & Padl(INF(rs3("rate_ex"), 2), 8, " ") & Space(0) & Padl(INF(rs3("value"), 2), 13, " ") ' & Space(4) & Padl(INF(v1, 2), 14, " ")
             'Print #a, Space(9) + Space(1) + Padl(INF(rs3("nett_kgs"), 3), 10, " ") & Space(1) & Padl(INF(rs3("rate_ex"), 2), 8, " ") & Space(0) & Padl(INF(rs3("value"), 2), 13, " ") ' & Space(4) & Padl(INF(v1, 2), 14, " ")
             Print #a, Space(3) + Space(0) + Padl(INF(rs3("nett_kgs"), 3), 10, " ") & Space(5) & Padl(INF(rs3("rate_ex"), 2), 8, " ") & Space(1) & Padl(INF(rs3("value"), 2), 13, " ") ' & Space(4) & Padl(INF(v1, 2), 14, " ")  '---Prasad
             'Print #a, Space(6) + Padr(Trim(Desc2), 22, " ") + Space(1) + Padr(UNT, 20, " ")
             
             If Trim(tdesc) <> "" Then
                Print #a, Space(5) + Padr(tdesc, 20, " ")
                k = k + 1
                cnt = cnt + 1
             End If
             'If Trim(rs3!proremarks <> "") Then
              '  Print #a, Space(5) + Padr(rs3!proremarks, 80, " ")
               ' k = k + 1
                'cnt = cnt + 1
             'End If
             'Print #a,  -  Prasad
            k = k + 4
            cnt = cnt + 4
            sno1 = sno1 + 1
            tdesc = " "
    
        Set UOMRS = New Recordset
        UOMRS.Open "SELECT DESCRIPTION FROM IG_PACKTYPE WHERE PACK_TYPE='" & rs3!pack_type & "'", Cnn, adOpenStatic, adLockBatchOptimistic
        UOMRS.MoveFirst
        
        Set COMMODITY = New Recordset
        COMMODITY.Open "SELECT DESCRIPTION FROM IG_PRODUCTTYPE WHERE PRODUCT_TYPE='" & rs3("PRODUCT_TYPE") & "' ", Cnn, adOpenStatic
        COMMODITY.MoveFirst

        UNT = UOMRS("description")
        Set rs5 = New Recordset
        rs5.Open "select distinct a.product_code,b.description,l.description as ldesc,a.packs,a.nett_kgs,a.bed_per,a.bed_amt,a.aed_per,a.aed_amt,a.value,a.rate_ex,1 as rate_units,d.bo_type,d.bo_no,spack_no,epack_no,packno_code,a.invsno from ig_Rinvdt a,ig_Rproduct b,ig_Rbodt d,ig_Rbohd e,ig_lot l where l.lot_code = d.lot_code and e.bo_type=d.bo_type and e.bo_no=d.bo_no and e.divcode=a.divcode and" & _
                " e.inv_no=a.inv_no and e.inv_type=a.inv_type and A.divcode=b.divcode AND A.PRODUCT_CODE=B.PRODUCT_CODE AND A.divcode=D.divcode AND A.PRODUCT_CODE=D.PRODUCT_CODE AND A.CONT_TYPE=D.CONT_TYPE AND A.CONT_NO=D.CONT_NO and a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(U, 1, 2)) & "' and a.inv_no between '" & Trim(Mid(V, 1, 8)) & "' and '" & Trim(Mid(W, 1, 8)) & "'and a.divcode=b.divcode and " & _
                " a.product_code=b.product_code and a.product_code='" & rs3("product_code") & "' and a.invsno=d.sl_no" & _
                " and a.inv_no='" & RS2("inv_no") & "' ", Cnn, adOpenStatic, adLockBatchOptimistic

                     
            pack_no = " "
            tot1 = tot1 + rs3!value
            rs3.MoveNext
            ci = ci + 1
            rsb.MoveNext
    Loop
     
    If sno1 = 5 Then
        Print #a,
        Print #a,
        Print #a,
    ElseIf sno1 = 6 Then
        Print #a,
        Print #a,
    ElseIf sno1 = 7 Then
        Print #a,
    ElseIf sno1 = 4 Then
        Print #a,
        Print #a,
        Print #a,
        Print #a,
    ElseIf sno1 = 3 Then
        Print #a,
        Print #a,
        Print #a,
        Print #a,
        Print #a,
    ElseIf sno1 = 2 Then
        Print #a,
        Print #a,
        Print #a,
        Print #a,
        Print #a,
        Print #a,
    End If
    
    

    
'    Set rsd = New Recordset
'
'    rsd.Open "select distinct a.product_code,b.description,sum(a.packs) as packs,sum(a.nett_kgs) as nett_kgs,sum(a.value) as value,sum(a.rate_ex) as rate_ex,b.pack_type,b.printprefix from ig_Rinvdt a,ig_Rproduct b,ig_bodt d,ig_Rbohd E where D.BO_NO=E.BO_NO AND D.BO_TYPE=E.BO_TYPE " & _
'            "AND D.DIVCODE=E.DIVCODE AND A.DIVCODE=D.DIVCODE AND a.divcode='" & divcode & "' and a.inv_type='" & Trim(Mid(u, 1, 2)) & "' and a.divcode=b.divcode and a.product_code=b.product_code and a.inv_no='" & RS2("inv_no") & "' and a.inv_no=E.INV_no and a.inv_type=E.INV_type and a.product_code=d.product_code  group by a.product_code,b.description,b.pack_type, b.printprefix ORDER BY A.product_code", cnn, adOpenStatic
'
'   pack_no = ""
'    Do While Not rsd.EOF
'        If rs5.State = adStateOpen Then rs5.Close
'        Set rs6 = New Recordset
'        rs6.Open "select distinct a.product_code,b.spack_no,b.epack_no,b.lot_code as ldesc,isnull(a.bo_no,'') as bo_no from ig_packnos a,ig_bodt b,ig_Rbohd C where a.product_code=b.product_code and a.packno_code=b.packno_code" & _
'                " and a.pack_type=b.pack_type and a.lot_code=b.lot_code and a.divcode=b.divcode AND C.BO_NO=B.BO_NO AND C.BO_TYPE=B.BO_TYPE AND C.DIVCODE=B.DIVCODE AND" & _
'                " a.pack_no>=spack_no and a.pack_no<=epack_no and a.bo_no='" & RS2("bo_no") & "' and INV_no='" & RS2("inv_no") & "' and a.product_code='" & rsd("product_code") & "' AND B.BO_TYPE='" & Left(u, 2) & "'   order by b.lot_code", cnn, adOpenStatic
'
'        Set rs5 = New Recordset
'        rs5.Open "select distinct a.product_code,b.spack_no,b.epack_no,b.lot_code as ldesc,a.pack_year from ig_packnos a,ig_bodt b,ig_Rbohd C where a.product_code=b.product_code and a.packno_code=b.packno_code" & _
'                " and a.pack_type=b.pack_type and a.lot_code=b.lot_code and a.divcode=b.divcode AND C.BO_NO=B.BO_NO AND C.BO_TYPE=B.BO_TYPE AND C.DIVCODE=B.DIVCODE AND" & _
'                " a.pack_no>=spack_no and a.pack_no<=epack_no and c.INV_no='" & RS2("inv_no") & "' and a.product_code='" & rsd("product_code") & "' AND B.BO_TYPE='" & Left(u, 2) & "' and b.bo_no='" & RS2("bo_no") & "' order by b.lot_code", cnn, adOpenStatic
'
'        'pack_no = " "
'        rs5.MoveFirst
'        lot_Des = ""
'        lot_desc = ""
'        GG = 1
'        Dim pp As String
'        pp = IIf(IsNull(rsd("printprefix") & ""), "", rsd("printprefix"))
'        While Not rs5.EOF
'        If rs5("spack_no") = rs5("epack_no") Then
'            If pack_no = "" Then
'                    pack_no = pp + CStr(rs5("spack_no"))
'            Else
'                    pack_no = pack_no + "," + pp + CStr(rs5("spack_no"))
'            End If
'        Else
'            If pack_no = "" Then
'                    pack_no = pp + CStr(rs5("spack_no")) + "-" + pp + CStr(rs5("epack_no"))
'            Else
'                    pack_no = pack_no + "," + pp + CStr(rs5("spack_no")) + "-" + pp + CStr(rs5("epack_no"))
'            End If
'        End If
'        rs5.MoveNext
'       Wend
'     rsd.MoveNext
'    Loop
'
'
'        pack_no1 = Mid$(pack_no, 1, 40)
'        pack_no2 = Mid$(pack_no, 41, 80)
'        pack_no3 = Mid$(pack_no, 81, 120)
'        pack_no4 = Mid$(pack_no, 121, 160)
'        pack_no5 = Mid$(pack_no, 161, 200)
             
        
'
'    Bed = IIf(IsNull(RSNOT("bed_per") Or RSNOT("bed_per") = 0), Padl("", 19, " "), Padl(RSNOT("bed_per"), 5, " ")) & Padl(INF(RS2("bed_amt"), 2), 14, " ")
'    If RS2("packing_chrg") = 0 Then
'    Print #a,
'    Else
'    Print #a, Space(4) & "Packing Charges : " & Space(12) & Space(39) & Padl(Format(RS2("packing_chrg"), "#0.00"), 14, " ")
'    End If
'    Print #a, Space(73) & Padl(Format(tot1 + RS2("packing_chrg"), "#0.00"), 14, " ")
'    Print #a,
'    Print #a, Space(4) & Padr(Trim(CStr(pack_no1)), 40, " ") & Space(17) & IIf(Bed = 0, " ", Bed)
'    Print #a, Space(4) & Padr(Trim(CStr(pack_no2)), 40, " ")
'    Print #a, Space(3) & Padr("", 35, " ") & Space(22) & IIf(IsNull(RS2("aed_amt")), " ", Padl(INF(RS2("aed_amt"), 2), 14, " "))
    
    
'    Dim NotRs As Recordset
'    Set NotRs = New Recordset
'    NotRs.Open "Select BED_Notify,AED_Notify from IG_Notify ", cnn, adOpenStatic
'    If Not NotRs.EOF Then
'        Print #a, Space(4) & NotRs("BED_Notify").value
'        Print #a, Space(4) & Padr(NotRs("AED_Notify").value, 30, " ") & Space(5);
'    Else
'        Print #a,
'        Print #a, Space(35);
'    End If
    
    t1 = 0
    Set rs = New Recordset
    rs.Open "select distinct d.tax_per,d.lsc_per,c.vehicle_no AS VEHICLE,(ISNULL(A.TCS_AMT,0)+ ISNULL(a.lsc_amt,0) +ISNULL(a.freight,0)+ISNULL(a.ins_amt,0)+ISNULL(a.fwd_chrg,0)) as others,PRE_TIME,REM_TIME," & _
            " a.bed_amt,a.aed_amt,a.cess_amt,a.tax_Amt,a.lsc_Amt,a.rnd_off,total_Amt,c.ordrefno," & _
            " c.ordredate,a.entdate,a.charity,A.REMARKS,a.matl_value,a.pre_time,a.rem_time,a.date   from ig_Rinvhd A,ig_Rbohd c,ig_Rinvdt d where " & _
            " a.inv_no='" & RS2(0) & "' and a.date='" & Format(RS2("DATE"), "yyyy/mm/dd") & "' " & _
            " AND a.INV_TYPE='" & RS2("inv_type") & "' and a.inv_no=d.inv_no" & _
            " and a.inv_type=d.inv_type  and a.divcode=d.divcode  and" & _
            " a.DATE=c.DATE and a.divcode=c.divcode and a.bo_no=c.bo_no and a.inv_no=c.inv_no and a.cust_code=c.cust_code and a.divcode=d.divcode", Cnn, adOpenStatic
    
     X = Num_To_Word(Round(rs("total_amt"), 0))
             tot3 = tot1 + rs!bed_amt + rs!aed_amt + rs!cess_amt + rs!tax_Amt + rs!lsc_Amt + rs!rnd_off
             tot1 = tot1 + rs!bed_amt + rs!aed_amt + rs!cess_amt + rs!Charity
            k = k + 1
'            If k <> 0 Then
'                For k = k To 39
'                    Print #a,
'                    k = k + 1
'                Next
'            End If
                     
            Print #a, Space(74) & Padl(INF(rs("matl_value"), 2), 14, " ")
            'Print #a, Space(77) & Padl(INF(rs3("value"), 2), 14, " ")
            If rs("charity") <> 0 Then
            Print #a, Space(74) & Padl(rs("charity"), 14, " ")
            Else
            Print #a,
            End If
           Print #a,
            Print #a,
            
            k = k + 2
            tot1 = rs("matl_value") + rs("cess_amt") + rs("charity")
            If divcode = "02" Then
                Print #a,
            End If
            If rs("others") <> Empty And rs("others") <> "0" Then
                Print #a, Space(57) & Padr("Packing charges:", 15, " ") & Space(2) & Padl(Format(rs("others"), "#.00"), 14, " ")
            Else
             Print #a,
            End If
             Print #a,
            If RSNOT.RecordCount > 0 Then
                'Print #a, Space(15) & Padr(" ", 40, " ") & Space(13) & Padl(" ", 5, " ") & Space(3) & Padl(INF(Rs("cess_amt"), 2), 14, " ")
                Print #a, Space(57) & "M.CESS  " & Padl("1" & "%", 6, " ") & Space(3) & Padl(INF(rs("cess_amt"), 2), 14, " ")
                'Print #a, Space(85) & Padl(INF(tot1, 2), 14, " ")
                k = k + 2
            Else
                Print #a, Space(15) & Space(40) & Space(13) & Space(1) & Space(1) & Padl(INF(rs("cess_amt"), 2), 14, " ")
                Print #a, Space(57) & "M.CESS  " & Padl("1" & "%", 6, " ") & Space(8) & Padl(INF(rs("cess_amt"), 2), 14, " ")
                'Print #a, Space(85) & Padl(INF(tot1, 2), 14, " ")
                k = k + 2
            End If
             If rs("tax_amt") <> Empty And rs("tax_amt") <> "0" Then
                 Print #a,
                 Print #a, Space(57) & "TNVAT   " & Padl(rs("tax_per") & "%", 6, " ") & Space(3) & Padl(INF(rs("tax_amt"), 2), 14, " ")
                 k = k + 1
             Else
                 Print #a,
                 Print #a,
                 k = k + 1
             End If
'            If Rs("others") <> Empty And Rs("others") <> "0" Then
'                Print #a, Space(57) & Padr("Packing charges:", 15, " ") & Space(2) & Padl(Format(Rs("others"), "#.00"), 14, " ")
'            Else
            If divcode <> "02" Then
            Print #a,
            End If
             k = k + 2
                        
             'If uu.RecordCount > 0 Then
              '  Print #a, Space(3) + "Delivery At :" + Space(2) + Padr(uu("add1"), 25, " ")
               ' Print #a, Space(18) + Padr(uu("add2"), 25, " ") & Space(34) & Padl(INF(Rs("rnd_off"), 2), 14, " ")
               ' Print #a, Space(18) + Padr(uu("city"), 15, " ")
               ' Print #a, Space(77) & Chr(27) + "E" & Padl(INF(Rs("total_amt"), 2), 14, " ") & Chr(27) + "F"
               ' k = k + 4
             'Else
            
                Print #a, Space(16) + Padr(" ", 25, " ") & Space(33) & Padl(INF(rs("rnd_off"), 2), 14, " ")
                If divcode <> "02" Then
                Print #a,
                End If
                Print #a, Space(74) & Chr(27) + "E" & Padl(INF(rs("total_amt"), 2), 14, " ") & Chr(27) + "F"
                k = k + 3
             'End If
            If divcode = "02" Then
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
             Print #a,
             k = k + 1
             aa = "": B = 0:
             Print #a, Space(23) + Chr(27) + "E" + Padr(Trim(Mid$(Num_To_Word(CStr(rs("total_amt"))), 8, Len(Num_To_Word(CStr(rs("total_amt")))))), 70, " ") + Chr(27) + "F"
             Print #a,
             k = k + 2
            Print #a, Space(16) + Padr("", 25, " ") + Space(23) + Padr(rs("pre_time"), 25, " ")
            Print #a, Space(16) + Padr(rs("VEHICLE"), 25, " ")
            Print #a, Space(7) + Padr("", 25, " ") + Space(32) + Padr(rs("rem_time"), 25, " ")
            Print #a, Space(10) + Padr(Format(rs("date"), "dd-mm-yy"), 25, " ")
             Print #a,
'             If Rs("tax_per") <> Empty And Rs("tax_per") <> "0" Then
'               ' *** Total AED & BED amt in Words ***
'                 x = IIf(Rs!bed_amt + Rs!aed_amt = 0, " ", Replace(Num_To_Word(Round(Rs!bed_amt + Rs!aed_amt, 0)), "  ", " "))
'                 x = Replace(x, "RUPEES ", "")
'                 If Len(x) > 40 Then
'                    If Mid(x, 40, 1) = " " Or Mid(x, 41, 1) = " " Then
'                        Print #a, Space(10) & Padr(Mid(x, 1, 40), 40, " ");
'                        Print #a, Padr(Mid(x, 41, Len(x)), 40, " ")
'                    Else
'                        aa = Right(x, 8)
'                        For j = 1 To 8
'                            If Mid(aa, j, 1) = " " Then
'                                Exit For
'                            End If
'                        Next j
'                        B = 40 - 8 + (j - 1)
'                        Print #a, Space(10) & Padr(Mid(x, 1, B), 40, " ");
'                        Print #a, Padr(Mid(x, B + 1, Len(x)), 40, " ")
'                    End If
'                ElseIf Len(x) > 0 Then
'                        Print #a, Space(10) & Padr(Mid(x, 1, Len(x)), 40, " ")
'                End If
'                If Len(x) = 0 Then
'                        Print #a, Space(10)
'                End If
'
'             Else
'                    x = Rs("remarks")
'                    If Len(x) > 70 Then
'                    If Mid(x, 70, 1) = " " Or Mid(x, 71, 1) = " " Then
'                        Print #a, Space(10) & Padr(Mid(x, 1, 70), 70, " ")
'                        Print #a, Space(10) & Padr(Mid(x, 71, Len(x)), 70, " ")
'                    Else
'                        aa = Right(x, 8)
'                        For j = 1 To 8
'                            If Mid(aa, j, 1) = " " Then
'                                Exit For
'                            End If
'                        Next j
'                        B = 80 - 8 + (j - 1)
'                        Print #a, Space(10) & Padr(Mid(x, 1, B), 70, " ")
'                        Print #a, Space(10) & Padr(Mid(x, B + 1, Len(x)), 70, " ")
'                    End If
'                ElseIf Len(x) > 0 Then
'                        'Print #a, Space(10) & Padr(Mid(X, 1, Len(X)), 70, " ")
'                End If
'                If Len(x) = 0 Then
'                        'Print #a, Space(10)
'                End If
'
'             End If

             RS2.MoveNext
             'Print #a, Chr(12)
            Print #a,
            Print #a,
            Print #a,
            Print #a,
            'Print #a, Space(10) & "PREPARED BY" & Space(20) & "CHECKED BY"
            
            Print #a, Chr(12)
Loop

    Close #a
'a = FreeFile
'Open "C:\WSINV.BAT" For Output As #a
'Print #a, "CD\"
'Print #a, "C:"
'Print #a, "CD\"
'Print #a, "type WSINV.TXT> PRN"
'Close
'RPTV.txtfile = "C:\WSINV.TXT"
'RPTV.Batfile = "C:\WSINV.BAT"
a = FreeFile
Call KALBATPROCESS("WSINV")
er1:
    If Err.Number = 3021 Then
        'MsgBox "Please enter the family details for this employee", vbInformation, head
        Close
    End If

End Sub


