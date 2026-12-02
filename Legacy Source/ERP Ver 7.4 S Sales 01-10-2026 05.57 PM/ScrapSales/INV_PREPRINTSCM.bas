Attribute VB_Name = "INV_PREPRINTSCM"
Private DName As String
Private DAdd1 As String
Private DAdd2 As String
Private DAdd3 As String
Private DCity As String
Private DState As String
Private DPhone As String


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
Public Sub Inv_PrePrint_scm(U As String, V As String, W As String, rh As String, ln As String, c As Integer)
Dim Jk As Recordset
Dim rs As New Recordset
Dim rs1, RS2, rs3, rs4, rs5, rs6    As Recordset
Dim pack_no, pack_no1, pack_no2     As String
Dim pack_no3, pack_no4, pack_no5    As String
Dim OrderNo, OrderDate, Blend       As String
Dim Y1, Y2, Rup, rup1, date1        As String
Dim BEDPer, Eduper, HSCESSPER       As Double
Dim Cones, s1, s2                   As String
Dim DblVat4 As Double
Dim DblVat1 As Double
Dim DblTaxper As Double
Dim cexinvno As String
Dim LotCode As String
Dim tpacks As Integer
Dim tkgs As Double
Dim TAmt As Double

On Error GoTo Inv_PrePrintFormNEW_Error
Set Cnn = New Connection
Cnn.Open connectstring


Set RPTV = New Report.ReportView
Close
Close #a
a = FreeFile
'Open "C:\PPINV.TXT" For Output As #a
 Open KALFOLDERDATA & "\PPINV.TXT" For Output As #a
SR = CStr(pdate) + Space(2)
U = Left(U, 2)
    
Set rs10 = New Recordset
rs10.Open "SELECT * FROM IG_wINVHD WHERE DIVCODE='" & divcode & "' AND INVoNO BETWEEN '" & V & "' AND '" & W & "' AND INV_TYPE='" & U & "'", Cnn

Do While Not rs10.EOF

pg1 = 1
va = 1
c = 0: I = 0
BEDPer = 0: Eduper = 0: HSCESSPER = 0
OrderNo = "": OrderDate = ""
Y1 = "": Y2 = "": s1 = "": s2 = "": Blend = ""
Rup = "": rup1 = "": Cones = ""
pack_no1 = "": pack_no2 = "": pack_no3 = "": pack_no4 = "": pack_no5 = ""
Dim InvoiceColumn As String
Dim C1 As Integer
'Set paramrs = New Recordset
'paramrs.Open "select isnull(InvoiceParameter,'I') from ig_wparam where divcode='" & divcode & "' ", Cnn, adOpenStatic

''    Qry = ""
''    Qry = "SELECT A.INV_NO,A.DATE,a.inv_type"
''    Qry = Qry & " ,ISNULL((SELECT ISNULL(DELCODE,'')AS DELCODE FROM IG_BOHD WHERE ISNULL(INV_NO,'')=ISNULL(A.INV_NO,'') AND BO_NO=A.BO_NO AND BO_TYPE=A.BO_TYPE AND DIVCODE=A.DIVCODE),'')AS DELCODE"
''    Qry = Qry & " ,ISNULL((SELECT ISNULL(SLCODE,'')AS SCODE FROM FA_SLMAS WHERE SLCODE=A.CUST_CODE),'')AS SCODE,ISNULL((SELECT ISNULL(SLNAME,'')AS SNAME FROM FA_SLMAS WHERE SLCODE=A.CUST_CODE),'')AS SNAME ,ISNULL((SELECT ISNULL(ADD1,'')AS SADD1   FROM FA_SLMAS WHERE SLCODE=A.CUST_CODE),'')AS SADD1"
''    Qry = Qry & " ,ISNULL((SELECT ISNULL(ADD2,'')AS SADD2   FROM FA_SLMAS WHERE SLCODE=A.CUST_CODE),'')AS SADD2,ISNULL((SELECT ISNULL(ADD3,'')AS SADD3   FROM FA_SLMAS WHERE SLCODE=A.CUST_CODE),'')AS SADD3"
''    Qry = Qry & " ,ISNULL((SELECT ISNULL(slname,'')AS agent   FROM FA_SLMAS WHERE SLCODE=A.agent_CODE),'')AS Agent"
''    Qry = Qry & " ,ISNULL((SELECT ISNULL(CITY,'')AS SCITY   FROM FA_SLMAS WHERE SLCODE=A.CUST_CODE),'')AS SCITY,ISNULL((SELECT ISNULL(STATE, '')AS STATE   FROM FA_SLMAS WHERE SLCODE=A.CUST_CODE),'')AS STATE"
''    Qry = Qry & " ,ISNULL((SELECT ISNULL(TINNO,'')AS TINNO   FROM FA_SLMAS WHERE SLCODE=A.CUST_CODE),'')AS TINNO,ISNULL((SELECT ISNULL(COUNTRY, '')AS COUNTRY   FROM FA_SLMAS WHERE SLCODE=A.CUST_CODE),'')AS COUNTRY"
''    Qry = Qry & " ,ISNULL((SELECT ISNULL(CGST,'')AS CSTNO   FROM FA_SLMAS WHERE SLCODE=A.CUST_CODE),'')AS CSTNO,ISNULL((SELECT ISNULL(TNGST, '')AS TNGST   FROM FA_SLMAS WHERE SLCODE=A.CUST_CODE),'')AS TNGST"
''    Qry = Qry & " ,ISNULL((SELECT ISNULL(DESCRIPTION,'') AS PDESC FROM IG_PRODUCT WHERE PRODUCT_CODE=B.PRODUCT_CODE AND DIVCODE=A.DIVCODE AND DIVCODE=B.DIVCODE),'') AS PDESC"
''    Qry = Qry & " ,ISNULL((SELECT ISNULL(PRODUCT_CODE,'') AS PCODE FROM IG_PRODUCT WHERE PRODUCT_CODE=B.PRODUCT_CODE AND DIVCODE=A.DIVCODE AND DIVCODE=B.DIVCODE),'') AS PCODE"
''    Qry = Qry & " ,ISNULL((SELECT ISNULL(TARIFFHEAD,'') AS TARIFFHEAD FROM IG_PRODUCT WHERE PRODUCT_CODE=B.PRODUCT_CODE AND DIVCODE=A.DIVCODE AND DIVCODE=B.DIVCODE),'') AS TARIFFHEAD"
''    Qry = Qry & " ,ISNULL((SELECT C1.[DESCRIPTION]  FROM IG_PRODUCT A1,IG_PRODUCTTYPE C1 WHERE  A1.PRODUCT_TYPE=C1.PRODUCT_TYPE and A1.PRODUCT_CODE=B.PRODUCT_CODE AND A1.DIVCODE=B.DIVCODE),'') AS Producttype"
''    Qry = Qry & " ,ISNULL((SELECT ISNULL(typecode,'') AS formtype FROM po_formtype WHERE TYPECODE=A.FORM_TYPE ),'') AS formtype"
''    Qry = Qry & " ,SUM(ISNULL(B.PACKS   ,0)) AS NOFPACKS,SUM(ISNULL(B.NETT_KGS,0)) AS NETKGS,ISNULL(ROUND(B.RATE_EX,2),0)AS IRATE,ISNULL(sum(b.VALUE),0)AS IVALUE,ISNULL(B.TAX_PER,0)AS TAXPER,ISNULL(a.TAX_AMT,0)AS TAXAMT"
''    Qry = Qry & " ,ISNULL((SELECT ISNULL(abbr,'')AS TAXNAME FROM IG_TAX WHERE TAX_CODE=B.TAX_CODE),'')AS TAXNAME"
''    Qry = Qry & " ,A.VEHICLE_NO AS VNO,ISNULL((SELECT ISNULL(NAME,'PARTY TRANSPORT') AS TRANSPORT FROM IG_CARRIER WHERE CARRIER_CODE=A.CARRIER_CODE),'PARTY TRANSPORT')AS TRANSPORT"
''    Qry = Qry & " ,'' AS ORDERNO,'' AS PSLIPNO,'' AS GRNO,'' AS GRDT,'' AS LICNO,'' AS OTHERS,B.PRODUCT_CODE"
''    Qry = Qry & " ,TAXMODE=CASE WHEN ISNULL((SELECT ISNULL(STATE_CODE,'') FROM PP_DIVMAS WHERE DIVCODE=A.DIVCODE),'')=ISNULL((SELECT ISNULL(STATE_CODE,'') FROM FA_SLMAS WHERE SLCODE=A.CUST_CODE),'') THEN 'VAT  ' ELSE '' END"
''    Qry = Qry & " ,ISNULL(A.RND_OFF,0)AS RNDAMT,(isnull(a.PACKING_CHRG,0)+isnull(a.handlingrate,0)) as PACKING_CHRG,ISNULL(VEHICLE_NO,'') AS TRUCKNO,ISNULL(LR_NO,'') AS LRNO,PRE_TIME,REM_TIME,isnull(FREIGHT,0) as FREIGHT,isnull(A.CESS_PER,0) as CESSPER,ISNULL(A.CESS_AMT,0) AS CESSAMT,ISNULL(A.BED_AMT,0) AS BEDAMT"
''    Qry = Qry & " ,ISNULL(B.BED_PER,0) AS BEDPER,isnull(a.TOTAL_AMT,0) AS TOTAL_AMT,isnull(a.Taxablevalue,0) AS Taxablevalue,isnull(b.rate_kg,0) as rate_kg,isnull(a.DiscountAmt,0) as DiscountAmt,isnull(b.CashDiscountPer,0) as CashDiscountPer, isnull(a.hUNDY_CHRG,0) as hundy_chrg,isnull(a.bank_CHRG,0) as bank_chrg,form_type againstform"
''    Qry = Qry & " ,a.cr_days,b.product_code,A.LR_DATE,(SELECT D1.BED_NOTIFY FROM IG_PRODUCT A1,IG_PRODUCTTYPE C1,IG_NOTIFY D1 WHERE d1.notify_code=c1.notify_Code and A1.PRODUCT_TYPE=C1.PRODUCT_TYPE AND"
''    Qry = Qry & " C1.PRODUCT_CAT=D1.PRODUCT_CAT AND A1.PRODUCT_CODE=B.PRODUCT_CODE AND A1.DIVCODE=B.DIVCODE) AS BEDNOTIFY ,b.lotcode,b.cont_no,b.cont_type"
''    Qry = Qry & " ,(SELECT c1.description fROM IG_PRODUCT A1,IG_PRODUCTTYPE C1 "
''    Qry = Qry & " WHERE  A1.PRODUCT_TYPE=C1.PRODUCT_TYPE AND A1.PRODUCT_CODE=B.PRODUCT_CODE AND A1.DIVCODE=B.DIVCODE) AS Commodity,isnull(frttax,'A') as frttax, "
''    Qry = Qry & " B.LOTCODE,isnull(a.CHARITY,0) as CHARITY FROM IG_INVHD AS A,IG_INVDT AS B WHERE A.DIVCODE=B.DIVCODE AND A.INV_TYPE=B.INV_TYPE"
''    Qry = Qry & " AND A.INV_NO=B.INV_NO AND A.DIVCODE='" & Spinmod.divcode & "' AND A.INV_NO='" & rs10("inv_no") & "' and a.inv_type='" & U & "'"
''    Qry = Qry & " GROUP BY A.INV_NO,A.DATE,A.CUST_CODE,A.DIVCODE,B.DIVCODE,B.PRODUCT_CODE,B.TAX_PER,B.TAX_CODE,A.VEHICLE_NO,A.CARRIER_CODE,A.BO_NO,A.BO_TYPE,ISNULL(A.RND_OFF,0),LR_NO,PRE_TIME,REM_TIME,FREIGHT,A.CESS_PER,A.CESS_AMT,A.BED_AMT,B.BED_PER,a.total_amt,b.rate_kg,a.DiscountAmt,b.CashDiscountPer,a.bank_chrg,a.hundy_chrg,b.lotcode,a.PACKING_CHRG,b.product_code,b.cont_no,b.cont_type ,a.cr_days,a.agent_code,A.LR_DATE,a.handlingrate,a.inv_type,a.tax_amt,A.FORM_TYPE,A.FRTTAX,a.Taxablevalue,a.againstform,B.RATE_EX,a.form_type,a.CHARITY"


 Qry = " "
 Qry = " SELECT A.invono,A.INVDT"
 Qry = Qry & " ,ISNULL((SELECT ISNULL(SLNAME,'')AS SNAME FROM FA_SLMAS WHERE SLCODE=A.party_code),'')AS SNAME ,ISNULL(("
 Qry = Qry & " SELECT ISNULL(ADD1,'')AS SADD1   FROM FA_SLMAS WHERE SLCODE=A.party_code),'')AS SADD1 ,ISNULL(("
 Qry = Qry & " SELECT ISNULL(ADD2,'')AS SADD2   FROM FA_SLMAS WHERE SLCODE=A.party_code),'')AS SADD2,ISNULL(("
 Qry = Qry & " SELECT ISNULL(ADD3,'')AS SADD3   FROM FA_SLMAS WHERE SLCODE=A.party_code),'')AS SADD3 ,ISNULL(("
 Qry = Qry & " SELECT ISNULL(CITY,'')AS SCITY   FROM FA_SLMAS WHERE SLCODE=A.party_code),'')AS SCITY,ISNULL(("
 Qry = Qry & " SELECT ISNULL(PIN, '')AS PINCD   FROM FA_SLMAS WHERE SLCODE=A.party_code),'')AS PINCD ,ISNULL(("
 Qry = Qry & " SELECT ISNULL(TINNO,'')AS TINNO   FROM FA_SLMAS WHERE SLCODE=A.party_code),'')AS TINNO,ISNULL(("
 Qry = Qry & " SELECT ISNULL(STATE, '')AS STATE   FROM FA_SLMAS WHERE SLCODE=A.party_code),'')AS STATE ,ISNULL(("
 Qry = Qry & " SELECT ISNULL(CGST,'')AS CSTNO   FROM FA_SLMAS WHERE SLCODE=A.party_code),'')AS CSTNO,ISNULL(("
 Qry = Qry & " SELECT ISNULL(COUNTRY, '')AS COUNTRY   FROM FA_SLMAS WHERE SLCODE=A.party_code),'')AS COUNTRY ,ISNULL(("
 Qry = Qry & " SELECT ISNULL(TNGST, '')AS TNGST   FROM FA_SLMAS WHERE SLCODE=A.party_code),'')AS TNGST ,ISNULL(("
 Qry = Qry & " SELECT ISNULL(is1.scrdesc,'') AS PDESC FROM ig_scraptype is1 WHERE is1.scrtyp=B.PROD_CODE AND DIVCODE=A.DIVCODE"
 Qry = Qry & " AND DIVCODE=B.DIVCODE),'') AS PDESC,SUM(ISNULL(B.QTY,0)) AS NETKGS,ISNULL(AVG(B.RATE),2)AS IRATE,ISNULL(SUM(B.AMOUNT),0)"
 Qry = Qry & " AS IVALUE,ISNULL(B.st_PER,0)AS TAXPER,ISNULL(A.tax,0)AS TAXAMT"
 'Qry = Qry & " ,ISNULL((SELECT ISNULL(DESCRIPTION,'')AS TAXNAME FROM ig_scraprate is1 WHERE TAX_CODE=B.TAX_CODE),'')AS TAXNAME ,isnull(A.VEHICLE_NO,'') AS VNO"
 Qry = Qry & " ,ISNULL((SELECT ISNULL(NAME,'')AS TRANSPORT FROM IG_CARRIER WHERE carrier_CODE=A.CARR_CODE),'')AS TRANSPORT"
 Qry = Qry & " ,'' AS ORDERNO,'' AS PSLIPNO,LR_NUMBER AS GRNO,LRDaTe AS GRDT,'' AS LICNO,'' AS OTHERS,B.PROD_CODE"
 Qry = Qry & " ,TAXMODE=CASE WHEN ISNULL((SELECT ISNULL(STATE_CODE,'') FROM PP_DIVMAS WHERE DIVCODE=A.DIVCODE),'')=ISNULL(("
 Qry = Qry & " SELECT ISNULL(STATE_CODE,'') FROM FA_SLMAS WHERE SLCODE=A.party_code),'') THEN 'VAT ' ELSE 'CST ' END"
 Qry = Qry & " ,ISNULL(A.roundoff,0)AS RNDAMT,a.Remarks,ISNULL(LR_NUMBER,'') AS LRNO,PREp_TIME,REM_TIME,a.credit_day,0 "
 Qry = Qry & " as FREIGHT,PREp_TIME,REM_TIME ,ISNULL(A.TOTALAMT,0)AS TOTAL_AMT,b.cess_per,b.TCS_per,b.EDUCESS_TCSPER,b.HSCESS_TCSPER"
 Qry = Qry & " ,ISNULL((A.TCS_AMT+a.EDUCESS_TCSAMT+a.HSCESS_TCSAMT),0)AS TCS_amt ,ISNULL(A.BED_AMT,0)AS BEDAMT ,ISNULL(A.AED_AMT,0)"
 Qry = Qry & " AS AEDAMT ,ISNULL(A.EDU_CESSAMT,0)AS EDUAMT ,(SELECT D1.BED_NOTIFY FROM IG_PRODUCT A1,IG_PRODUCTTYPE C1,IG_NOTIFY D1 WHERE d1.notify_code=c1.notify_Code and A1.PRODUCT_TYPE=C1.PRODUCT_TYPE AND"
 Qry = Qry & " C1.PRODUCT_CAT=D1.PRODUCT_CAT AND A1.PRODUCT_CODE=B.PROD_CODE AND A1.DIVCODE=B.DIVCODE) AS BEDNOTIFY,(SELECT c1.description fROM IG_PRODUCT A1,IG_PRODUCTTYPE C1 "
 Qry = Qry & " WHERE  A1.PRODUCT_TYPE=C1.PRODUCT_TYPE AND A1.PRODUCT_CODE=B.PROD_CODE AND A1.DIVCODE=B.DIVCODE) AS Commodity,ISNULL(A.hs_cessamt,0)AS HSCAMT"
 Qry = Qry & " ,ISNULL(A.CESS_AMT,0) AS CESSAMT, isnull(b.tcs_per,0) as Tcsper,isnull(a.tcs_amt,0) as TCSAmt,A.VEHICLENO,a.inv_type,isnull(MATL_VALUE,0) as MATL_VALUE  FROM"
 Qry = Qry & " ig_winvhd AS A,ig_winvdt AS B WHERE A.DIVCODE=B.DIVCODE AND A.INV_TYPE=B.INV_TYPE AND A.invono=B.invono AND"
 Qry = Qry & " A.DIVCODE='" & Spinmod.divcode & "' AND A.invono ='" & V & "'  AND A.INV_TYPE='" & U & "' GROUP BY A.invono,A.INVDT,A.party_code,A.DIVCODE,B.DIVCODE"
 Qry = Qry & " ,B.prod_code,B.st_PER,A.VEHICLENO,A.CARR_CODE,A.roundoff,A.tax"
 Qry = Qry & " ,A.TOTALAMT  ,A.BED_AMT,A.AED_AMT,A.EDU_CESSAMT,A.hs_cessamt,A.CESS_AMT,b.CESS_PER,a.TCS_AMT"
 Qry = Qry & " ,a.EDUCESS_TCSAMT,a.HSCESS_TCSAMT,b.TCS_PER,b.EDU_CESSPER,b.EDUCESS_TCSPER,a.LR_NUMBER,a.LRDATE,a.Remarks"
 Qry = Qry & " ,PREp_TIME,REM_TIME,b.tcs_per,a.tcs_amt,b.HSCESS_TCSPER,a.inv_type,PREp_TIME,REM_TIME,credit_day,MATL_VALUE "

    

        If Trim(Qry) <> "" Then
       Set invrs = FetchRecordSet(Qry)
       If invrs.EOF = True Then
          MsgBox "No Records Found To Print ...!", vbInformation + vbOKOnly, Spinmod.head
          Set invrs = Nothing
          Exit Sub
       End If
    Else
       MsgBox "Query is not passing to fetch Recordset ...!", vbInformation + vbOKOnly, Spinmod.head
       Exit Sub
    End If
    For I = 1 To 7
        Print #a,
    Next
    
    Print #a, Space(2) + Chr(27) + "E" & Space(70) & Padr("PRD/R/11", 10, "")
    Print #a,
    Print #a, Space(2) + Space(6) & Padr(invrs("inv_type") & " " & Format(Val(Right(invrs("invono"), 6)), "#0000"), 10, " ") & Space(10) + Padr(Format(invrs("invdt"), "dd/mm/yy"), 8, " ")
'    Print #a,
    Print #a, Space(68) + Padr(invrs("BEDNOTIFY"), 43, " ")
    Print #a, Space(1) + Padr(invrs("sname"), 43, " ")
    Print #a, Space(1) + Padr(invrs("sadd1"), 39, " ") & Space(28) & Padr("5205.11", 30, " ")
    Print #a, Space(1) + Padr(invrs("sadd2"), 39, " ") & Space(28)
    Print #a, Space(1) + Padr(invrs("sadd3"), 39, " ") & Space(28) & Padr(invrs("Commodity"), 30, " ")
    Print #a, Space(1) + Padr(IIf(invrs("SCITY") = "", "", invrs("SCITY") & ",") & invrs("STATE") & "," & IIf(invrs("COUNTRY") = "", "", invrs("COUNTRY")), 70, " ")
    Print #a,
    Print #a, Space(8) & Padr(invrs("TINNO"), 39, " ") & Space(21) & Padr(Format(invrs("invdt"), "DD/MM/YY") & " " & Format(invrs("prep_time"), "HH:MM"), 30, " ")
    Print #a, Space(8)
    Print #a, Space(8) & Padr(invrs("CSTNO"), 39, " ") & Space(21) & Padr(Format(invrs("invdt"), "DD/MM/YY") & " " & Format(invrs("Rem_time"), "HH:MM"), 30, " ")
    Print #a,
    'Print #a,
   
    orderref = ""
   
    'Call RETURNDELADD(invrs("delcode"))
    If DName = "" Then: DName = "DOOR DELIVERY"
    Print #a, Space(13) & Padr(DName, 40, " ") & "Order REF.  : " & orderref '-- M.M.P
    Print #a, Space(13) & Padr(DAdd1, 40, " ") '-- M.M.P
    If DPhone <> "" Then '-- M.M.P
    Print #a, Space(13) & Padr(DCity, 20, " ") & "Ph:" & Padr(DPhone, 17, " ") & "Cr Terms    : " & Padr(invrs("cr_days"), 5, " ")
    Else
    Print #a, Space(13) & Padr(DCity, 40, " ") & "Cr Terms    : " & Padr(invrs("credit_day"), 5, " ")
    End If
    Print #a, Space(13) & Padr(invrs("TRANSPORT"), 40, " ")
    'Print #a, Space(13) & Padr(invrs("truckno"), 40, " ") & "Agent Name  : " & Padr(invrs("Agent"), 40, " ")
    Print #a, Space(13) & Padr((""), 40, " ") & "Agent Name  : " & Padr((""), 40, " ")
    
    If invrs("LRNO") <> "" Then
        Print #a, Space(13) & Padr(invrs("LRNO") & Format(invrs("LR_DATE"), "dd/MM/YY"), 45, " ")
    Else
        Print #a,
    End If
  
    For I = 1 To 4
        Print #a,
    Next
    ci = 0
    
   tpacks = 0
   tkgs = 0
   TAmt = 0
   sl = 0
   ci = 0
   Do While Not invrs.EOF
        Set rs5 = New Recordset
        rs5.Open "select distinct a.product_code,isnull(b.spack_no,'') as spack_no,isnull(b.epack_no,'') as epack_no,b.lot_code as ldesc  from ig_packnos a,ig_bodt b,IG_BOHD C where a.product_code=b.product_code and a.packno_code=b.packno_code" & _
                " and a.pack_type=b.pack_type and a.lot_code=b.lot_code and a.divcode=b.divcode AND C.BO_NO=B.BO_NO AND C.BO_TYPE=B.BO_TYPE AND C.DIVCODE=B.DIVCODE AND" & _
                "  a.pack_no>=spack_no and a.pack_no<=epack_no and  INV_no='" & invrs("invono") & "' and a.product_code='" & invrs("prod_code") & "' AND B.bo_TYPE='" & U & "' AND a.Divcode='" & divcode & "' order by b.lot_code", Cnn, adOpenStatic
                
        pack_no = " "
        If rs5.RecordCount > 0 Then
           rs5.MoveFirst
        End If
        lot_Des = "":             lot_desc = "":             GG = 1:             ii = 1
        While Not rs5.EOF
              Set rs6 = New Recordset
                  rs6.Open "select distinct a.product_code,isnull(b.spack_no,'') as spack_no,isnull(b.epack_no,'') as epack_no,b.lot_code as ldesc  from ig_packnos a,ig_bodt b,IG_BOHD C where a.product_code=b.product_code and a.packno_code=b.packno_code " & _
                         "  and b.spack_no='" & rs5("spack_no") & "' and a.pack_type=b.pack_type and a.lot_code=b.lot_code and a.divcode=b.divcode AND C.BO_NO=B.BO_NO AND C.BO_TYPE=B.BO_TYPE AND C.DIVCODE=B.DIVCODE AND" & _
                         "  a.pack_no>=spack_no and a.pack_no<=epack_no and a.lot_code='" & rs5("ldesc") & "' and INV_no='" & invrs("invono") & "' and a.product_code='" & invrs("prod_code") & "' AND B.BO_TYPE ='" & U & "' AND a.Divcode='" & divcode & "' order by b.lot_code", Cnn, adOpenStatic

                 Do While Not rs6.EOF
                    If pack_no = " " Then
                        If rs6("spack_no") = rs6("epack_no") Then
                            pack_no = CStr(rs6("spack_no"))
                        ElseIf rs6("spack_no") <> rs6("epack_no") Then
                            pack_no = CStr(rs6("spack_no")) & "-" & CStr(rs6("epack_no"))
                        End If
                    Else
                        If CStr(rs6("spack_no")) = rs6("epack_no") Then
                            pack_no = pack_no & "," & CStr(rs6("spack_no"))
                        ElseIf rs6("spack_no") <> rs6("epack_no") Then
                            pack_no = pack_no & "," & CStr(rs6("spack_no")) & "-" & CStr(rs6("epack_no"))
                        End If
                    End If
                     rs6.MoveNext
                 Loop
            rs5.MoveNext
         Wend
       sl = sl + 1
        Print #a, Space(1) & Padr(sl & "). " & invrs("PDESC"), 36, " ") & Padl((""), 4, " ") & Padl(Format(invrs("NETKGS"), "#.000"), 14, " ") & Padl(INF(invrs("IRATE"), 2), 15, " ") & Padl(INF(invrs("IVALUE"), 2), 16, " ")
        If Len(invrs("pdesc")) > 32 Then
            Print #a, Space(5) & Padr("    " & Mid(invrs("PDESC"), 32, Len(invrs("pdesc"))), 36, " ")
            ci = ci + 1
        End If
'        If Len(pack_no & "," & invrs("lotcode") & ", (" & Format(invrs("NETKGS") / invrs("NOFPACKS"), "#.000") & " Kgs.)") <= 35 Then
'            Print #a, Space(1) & Padr(pack_no & "," & invrs("lotcode") & ", (" & Format(invrs("NETKGS") / invrs("NOFPACKS"), "#.00") & " Kgs.)", 75, " ")
'        ElseIf Len(pack_no & "," & invrs("lotcode") & ", (" & Format(invrs("NETKGS") / invrs("NOFPACKS"), "#.000") & " Kgs.)") < 40 Then
'            Print #a, Space(1) & Padr(pack_no & "," & invrs("lotcode") & ",(" & Format(invrs("NETKGS") / invrs("NOFPACKS"), "#.00") & " Kgs.),", 75, " ")
'            Print #a, Space(1) & Padr(invrs("producttype"), 75, " ")
'            ci = ci + 1
'        Else
'            Print #a, Space(1) & Padr(pack_no & "," & invrs("lotcode") & ",", 75, " ")
'            Print #a, Space(1) & Padr("(" & Format(invrs("NETKGS") / invrs("NOFPACKS"), "#.00") & " Kgs.)", 75, " ")
'            ci = ci + 1
'        End If
        If Len(pack_no & ", (" & Format(invrs("NETKGS")) & " Kgs.)") <= 35 Then
            Print #a, Space(1) & Padr(pack_no & ", (" & Format(invrs("NETKGS")) & " Kgs.)", 75, " ")
        ElseIf Len(pack_no & ",(" & Format(invrs("NETKGS")) & " Kgs.)") < 40 Then
            Print #a, Space(1) & Padr(pack_no & ",(" & Format(invrs("NETKGS")) & " Kgs.),", 75, " ")
            Print #a, Space(1)
            ci = ci + 1
        Else
            Print #a, Space(1) & Padr(pack_no & "", 75, " ")
            Print #a, Space(1) & Padr("(" & Format(invrs("NETKGS")) & " Kgs.)", 75, " ")
            ci = ci + 1
        End If



        'tpacks = tpacks + invrs("NOFPACKS")
        tkgs = tkgs + invrs("NETKGS")
        TAmt = TAmt + invrs("IVALUE")
        Print #a,
        invrs.MoveNext
        ci = ci + 3
        
   Loop
   
    For ci = ci To 9
        Print #a,
    Next
     
     invrs.MoveLast
     inv_type = invrs("inv_type")
     If inv_type = "JW" Then '-- M.M.P
       Print #a, Space(10) & "NOT FOR SALES JOB WORK PURPOSE ONLY "
     Else
       Print #a,
     End If
     Print #a,
     Print #a, Space(33) & Padl("", 8, " ") & Padl(Format(tkgs, "#.000"), 13, " ") & Space(17) & Padl(INF(invrs("matl_value"), 2), 14, " ")
     Print #a,
     Print #a,
     Print #a,
     
    'If invrs("Freight") <> 0 And invrs("frttax") = "A" Then
    If invrs("Freight") <> 0 Then
       
       Print #a, Space(73) & Padl(INF(invrs("Freight"), 2), 12, "")
    Else
        Print #a,
    End If
'    If invrs("CHARITY") > 0 Then
'        Print #a, Space(1) & Padr("", 60, "") & Padr("Charity", 18, "") & Format(invrs("charity"), "#.00")
'     Else
        
'     End If
     
     If invrs("cessamt") <> 0 Then
        Print #a, Space(73) & Padl(INF(invrs("cessamt"), 2), 12, "")
        If invrs("tcs_amt") <> 0 Then
            Print #a, Space(31) & Padl("TCS ", 25, "") & Space(1) & Padr(invrs("TCSper") & " %", 5, "") & "          " & " " & Padl(INF(invrs("TCSamt"), 2), 12, "")
        Else
            Print #a,
        End If
     Else
          Print #a,
          If invrs("tcs_amt") <> 0 Then
            Print #a, Space(31) & Padl("TCS ", 25, "") & Space(1) & Padr(invrs("TCSper") & " %", 5, "") & "          " & " " & Padl(INF(invrs("TCSamt"), 2), 12, "")
        Else
            Print #a,
        End If
     End If
     
     
     Taxablevalue = 0
     Taxablevalue = invrs("matl_value") + invrs("tcsamt")
     If Taxablevalue <> 0 Then
        Print #a, Space(73) & Padl(INF(Taxablevalue, 2), 12, "")
        Print #a,
     Else
          Print #a,
          Print #a,
     End If
     Print #a,
     
    If invrs("Taxamt") <> 0 Then '-- M.M.P
            Print #a, Space(31) & Padl(invrs("Taxmode") & " @", 25, "") & Space(1) & Padr(invrs("taxper") & " %", 5, "") & "----------" & " " & Padl(INF(invrs("taxamt"), 2), 12, "")
            Print #a,
    Else
        If invrs("againstform") <> "" Then '-- M.M.P
            Print #a, Space(55) & "Against -> " & Padr(invrs("againstform"), 10, "") & Space(5) & "0.00"
            Print #a,
        Else
            Print #a,
            Print #a,
        End If
    End If
     'If invrs("frttax") = "B" Then
        If invrs("Freight") <> 0 Then
             Print #a, Space(53) & Padr("Freight Charges", 20, "") & Padl(INF(invrs("Freight"), 2), 12, "")
        Else
             Print #a,
        End If
'     Else
'         Print #a,
'     End If
     
'     If invrs("PACKING_CHRG") <> 0 Then
'        Print #a, Space(73) & Padl(INF(invrs("PACKING_CHRG"), 2), 12, "")
'
'     Else
       Print #a,
       
'     End If
     
     '-------------- Amount in words Sliptup
     TAmt = invrs("total_amt")
     p = 0
     uu = ""
     uu = UCase(Left(Mid(Trim(Mid(Num_To_Word(TAmt), 9)), 1, 100), 100))
     p = InStr(45, uu, " ")
     l = Len(uu)
     
     '--------------- Amount in words Sliptup
     Print #a, Space(1) & Left(uu, p)
     
     ci = ci + 3
    
    If invrs("RNDamt") <> 0 Then
     Print #a, Space(1) & Padr(Right(uu, l - p), 72, " ") & Padl(Format(invrs("RNDamt"), "#0.00"), 12, "")
       Print #a,
       ci = ci + 1
     Else
        Print #a, Space(1) & Padr(Right(uu, l - p), 72, " ")
        Print #a,
     End If
     If invrs("total_amt") <> 0 Then
        Print #a, Space(73) & Padl(INF(invrs("total_amt"), 2), 12, "")
       ci = ci + 1
       Else
           Print #a,
     End If
ci = ci + 1

Print #a, Chr(18) + Chr(12) + Chr(27) + "F"
 If rs10.EOF = True Then
 Exit Do
 Else
    rs10.MoveNext
 End If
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
Exit Sub
Inv_PrePrintFormNEW_Error:
    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Inv_PrePrintFormNEW of Module Inv_Preprint", vbInformation, head

End Sub
Public Function FetchRecordSet(ByVal sQry As String) As ADODB.Recordset
   Dim TmpCn As New ADODB.Connection
   Dim TmpRs As New ADODB.Recordset
   
On Error GoTo FetchRecordSet_Err
    '===========For Opening Temp.Connection
    TmpCn.Open connectstring
    '===========For Opening Temp.RecordSet
    If TmpCn.State > 0 Then
       With TmpRs
            .Open sQry, TmpCn, adOpenStatic, adLockReadOnly
       End With
       Set FetchRecordSet = TmpRs
    End If
    Exit Function
    
FetchRecordSet_Err:
    MsgBox Err.Number & " :-" & vbCrLf & Err.Description, vbInformation + vbOKOnly, Spinmod.head
    Set TmpCn = Nothing
    Set TmpRs = Nothing
    Exit Function
    
End Function

Private Sub RETURNDELADD(ByVal DCode As String)
  Dim Qry As String: Qry = ""
  Dim tRs As New ADODB.Recordset
  DName = "": DAdd1 = "": DAdd2 = "": DAdd3 = "": DCity = "": DState = "": DPin = "": DPhone = ""
    
On Error GoTo RETURNDELADD_Err
  
  Qry = "SELECT ISNULL(cNAME,'') AS DNAME,ISNULL(ADD1,'') AS DADD1,ISNULL(ADD2,'') AS DADD2,ISNULL(ADD3,'') AS DADD3,ISNULL(CITY,'') AS DCITY,'' AS DSTATE,ISNULL(PIN,'')AS DPIN,isnull(phone,'') DPhone"
  Qry = Qry & " FROM IG_DELadd WHERE delcode='" & DCode & "' "
  
  Set tRs = FetchRecordSet(Qry)
  If tRs.EOF = False Then
     DName = IIf(IsNull(tRs.Fields("DNAME").value), "", tRs.Fields("DNAME").value)
     DAdd1 = IIf(IsNull(tRs.Fields("DADD1").value), "", tRs.Fields("DADD1").value)
     DAdd2 = IIf(IsNull(tRs.Fields("DADD2").value), "", tRs.Fields("DADD2").value)
     DAdd3 = IIf(IsNull(tRs.Fields("DADD3").value), "", tRs.Fields("DADD3").value)
     DCity = IIf(IsNull(tRs.Fields("DCITY").value), "", tRs.Fields("DCITY").value)
     DState = IIf(IsNull(tRs.Fields("DSTATE").value), "", tRs.Fields("DSTATE").value)
     DPhone = IIf(IsNull(tRs.Fields("Dphone").value), "", tRs.Fields("Dphone").value)
  End If
  Set tRs = Nothing
  Exit Sub
  
RETURNDELADD_Err:
  MsgBox Err.Number & " :-" & vbCrLf & Err.Description, vbInformation + vbOKOnly, Spinmod.head
  Set tRs = Nothing
  Exit Sub
End Sub






