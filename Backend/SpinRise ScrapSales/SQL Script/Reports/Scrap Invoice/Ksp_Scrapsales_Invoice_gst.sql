/*
    Ksp_Scrapsales_Invoice_gst
    Scrap Invoice print (CrystalReportService\Reports\ScrapSales\Reports\ScrapInvoiceReport.rpt).
    The ERP 7.4 Scrap Invoice screen calls the same procedure.

    JAT procedure as on 27-Nov-2026 (with the CancelFlg column), with one change:
    Change 27-Nov-2026: the year in the printed invoice number (inv_noPrefix) is the financial year of
    the invoice date, not the latest year in PP_YEAR. An invoice of 12-04-2025 prints .../25-26,
    the number registered on its e-invoice.

    Change 30-Nov-2026 (QA): Place of Supply (column d_cname, the report's @pos) is the State name and
    code of the invoice's Delivery Address GST State - the value that decides CGST+SGST or IGST - not the
    Despatch To city. An invoice without a stored Delivery Address (ERP 7.4) uses the customer's GST State.
    Needs 00_Transaction_Add_Columns (IG_WINVHD.Del_Code).

    Test (read-only):  EXEC dbo.Ksp_Scrapsales_Invoice_gst '01', '25000001', 'SS'
    Undo:              Rollback\Ksp_Scrapsales_Invoice_gst_before_place_of_supply.sql

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF OBJECT_ID('dbo.Ksp_Scrapsales_Invoice_gst', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.Ksp_Scrapsales_Invoice_gst AS RETURN 0;');
GO

ALTER PROCEDURE dbo.Ksp_Scrapsales_Invoice_gst (                
 @DIVCODE VARCHAR(2),                                               
 @INV_NO VARCHAR(10),                                               
 @INV_TYPE VARCHAR(10)                  
)                
AS                 
BEGIN                
SELECT                 
pd.DIVCODE as p_DIVCODE,pd.DIVNAME as p_DIVNAME,pd.cinno as p_cinno,pd.ADD1 as p_ADD1,pd.ADD2 as p_ADD2,pd.ADD3 as p_ADD3,pd.CITY as p_CITY,pd.statename as p_state,                                       
pd.PINCODE as p_PINCODE,pd.PHONE1 as p_PHONE1,pd.PHONE2 as p_PHONE2,pd.FAX as p_FAX,pd.EMAIL as p_EMAIL,                                              
pd.WEBADDR as p_WEBADDR,pd.CGSTDT as p_CGSTDT,pd.CGST as p_CGST,pd.RANGE as p_RANGE,pd.DIVISION as p_DIVISION,                                              
pd.COMM_CODE as p_COMM_CODE,pd.PAN as p_PAN,pd.TINNO as p_TINNO,pd.ecc as p_ecc,pd.DIVNAME,pd.DIV_PRINTNAME,                                              
pd.DIV_UNITNAME,(select DIV_LOGO FROM pp_divmas WHERE DIVCODE=@DIVCODE)DIV_LOGO,pd.gstinno AS p_gstinno,pd.gststatecode as p_gststcode,          
f.gstinno f_gstinno,f.gststatecode AS f_gststatecode,pd.COLLECTORATE,                
t.scrdesc AS prod_desc,left(hsn.code,4) AS hsn,t.hsn AS item_hsn,hsn.DESCRIPTION,                 
a.INV_TYPE,a.INVONO,a.INVDT,                
--isnull(pd.YarnInvPrefix,'')+ISNULL(INVTYPE.invprinthead,'')+'/'+(SELECT isnull(SUBSTRING( MAX(AYEAR),3,LEN(MAX(AYEAR))),'') FROM PP_YEAR)+'/'+                
--right(a.INVONO,5) as inv_noPrefix,                
--isnull(pd.YarnInvPrefix,'') AS inv_prefix,isnull(pd.YarnInvPrefix,'')+              
--    (SELECT isnull(SUBSTRING( MAX(AYEAR),3,LEN(MAX(AYEAR))),'') FROM PP_YEAR)+'/'+              
-- right(a.INVONO,5) as inv_noPrefix,     
a.inv_type +'/'+ right(a.INVoNO,5)+'/'+RIGHT('0' + CAST(YEAR(DATEADD(MONTH,-3,a.INVDT)) % 100 AS VARCHAR(2)), 2) + '-' + RIGHT('0' + CAST((YEAR(DATEADD(MONTH,-3,a.INVDT)) + 1) % 100 AS VARCHAR(2)), 2) as inv_noPrefix,                                                          
ISNULL(pd.HODivname,'') AS ho_add1,ISNULL(pd.HOADD1,'')as ho_add2,ISNULL(pd.HOCity,'')+ISNULL(pd.HOState,'')+'-'+ISNULL(pd.HOPin,'') AS ho_add3,pd.HOEmail,pd.HOPhone,                    
0.00 AS cashDiscountAmt,'' AS LOTCODE,                
case when a.rcm ='Y' then 'YES' Else 'NO' End rcm,                                
f.slcode as f_slcode,  --    a.EDUCESS_AMT,a.HSCESS_AMT,                                  
f.slname AS f_slname,isnull(f.add1,'') AS f_add1,isnull(f.add2,'') AS f_add2,isnull(f.add3,'') AS f_add3,isnull(f.city,'') AS f_city,isnull(f.pin,'') AS f_pin,                                  
f.state AS f_stateOld,f.country AS f_country,f.tngst AS f_tngst,f.tngstdt AS f_tngstdt,f.TINNO AS f_TINNO,f.pan as f_pan,                                              
b.PROD_CODE AS PRODUCT_CODE,t.UOM,                
k.NAME,k.BRANCH,k.ADD1,k.ADD2,k.ADD3,
isnull((select top 1 rtrim(ps.name) + ' (' + right('0' + rtrim(ps.gststatecode), 2) + ')' from IG_STATE ps
        where ps.gststatecode = isnull((select top 1 nullif(rtrim(da.gststatecode),'') from ig_deladd da
                                        where da.slcode = a.PARTY_CODE and da.delcode = a.Del_Code), f.gststatecode)),'') AS d_cname,                
isnull(k.IFSCCode,'') as IFSCCode,  isnull(k.acno,'') as acno,                
b.rate,b.QTY,isnull(b.AMOUNT,0.00) as itemTaxableValue,b.AMOUNT as itemValue,b.TOTALAMT AS itemTotalAmt,                
b.CESS_AMT,b.cgstper,isnull(b.cgstamt,0.00) AS cgstamt,b.sgstper,isnull(b.sgstamt,0.00) AS sgstamt,b.igstper,isnull(b.igstamt,0.00) AS igstamt,a.TAX_CODE,b.BED_PER,                
a.CEX_INV_TYPE,a.PAY_MODE,a.DEL_DATE,a.CREDIT_DAY AS crdays,a.CARR_CODE, a.LR_NUMBER AS lrno, a.LRDATE,               
          
f.slname AS consignee_name,          
--f.gstinno AS consignee_gstinno,                                      
--isnull(a.cons_add1,'') AS consignee_add1,isnull(a.cons_add2,'') AS consignee_add2,isnull(a.cons_add3,'') AS consignee_city,isnull(a.cons_add4,'') AS consignee_add4,                
--isnull(fst.gststatecode,0) AS consignee_statecode,                                    
--isnull(fst.NAME,'') AS consignee_statename, '' consignee_pin,f.pan as cosnsignee_Pan,          
          
a.PREP_TIME,a.REM_TIME,a.remarks,a.MATL_VALUE,a.BED_AMT,                 
b.st_per,a.bed_amt,b.bed_per,b.AED_PER,a.AED_AMT,b.SC_PER,a.SC_AMT,a.TAX AS taxAmt,a.TOTALAMT,a.VEHICLENO,a.EDU_CESSAMT,a.LESS_DUTY,a.CESS_AMT,a.roundoff,a.others,                
a.hs_CessAmt,a.TCs_per,a.tcs_amt,a.cgstamt AS headcgstamt,a.sgstamt AS headsgstamt,a.igstamt AS headigstamt,a.Bags_Det,                
a.carr_code, car.name  AS carrier_name,                
(CASE WHEN a.PAY_MODE='D' THEN 'Direct' WHEN a.PAY_MODE='A' THEN 'Demand Acceptence' when a.PAY_MODE='P' THEN 'Demand Payment' END)PayTerm_Desc,              
INVTYPE.invprinthead,INVTYPE.[DESCRIPTION] AS invType_description, a.REM_TIME,l.slname as agent,'' as po_no,'' as po_date,0 as freight,0  as insurance              
,(select max(irn_no) from  IG_WEinvoice einv where einv.divcode=a.divcode and einv.inv_no=a.INVONO and  einv.inv_type=a.inv_type and einv.date=a.INVDT and  isnull(einv.irn_no,'')<>'') irno                              
 ,(select max(ack_no)  ack_no  from  IG_WEinvoice einv where einv.divcode=a.divcode and einv.inv_no=a.INVONO and  einv.inv_type=a.inv_type and einv.date=a.INVDT and  isnull(einv.irn_no,'')<>'') ackno                              
 ,(select max(ack_date) ack_date from  IG_WEinvoice einv where einv.divcode=a.divcode and einv.inv_no=a.INVONO and  einv.inv_type=a.inv_type and einv.date=a.INVDT and  isnull(einv.irn_no,'')<>'') ackdt                              
 ,(select   QrcodeImg from   IG_WEinvoice einv where einv.divcode=a.divcode and einv.inv_no=a.INVONO and  einv.inv_type=a.inv_type ) QrImg,          
                                                                               
case when isnull(a.cons_add1 ,'') <> '' then isnull(a.cons_add1,'') else isnull(f.add1,'') end AS consignee_add1,                                          
case when isnull(a.cons_add2 ,'') <> '' then isnull(a.cons_add2,'')  else isnull(f.add2,'') end AS consignee_add2,                                                      
case when isnull(a.cons_add4 ,'') <> '' then isnull(a.cons_add4,'')  else ISNULL(f.add3,'') end AS consignee_add3, ''consignee_add4,                                                     
case when isnull(a.cons_add3 ,'') <> '' then isnull(a.cons_add3,'')  else isnull(f.city,'') end AS consignee_city,                                          
case when isnull(f.pin,'') <> '' then isnull(f.pin,'')  else  isnull(f.pin,'') end AS consignee_pin,            
case when isnull(f.state ,'') <> '' then isnull((select isnull(dd.name,'') from IG_STATE dd where f.GSTSTATECODE=dd.GSTSTATECODE ),'') else isnull(f.state,'') end AS consignee_statename,          
case when isnull(f.gstinno ,'') <> '' then isnull(f.gstinno ,'')  else f.gstinno  end AS consignee_gstinno,                                          
case when isnull(fst.gststatecode ,'') <> '' then isnull(fst.gststatecode,'')  else isnull(fst.gststatecode,'') end AS consignee_statecode,           
case when isnull(f.pan ,'') <> '' then isnull(f.pan,'')  else  isnull(f.pan,'') end AS cosnsignee_pan,'N'Cancelflg            
            
FROM  -- ig_winvhd a,ig_winvdt m,ig_scraptype c,fa_slmas d,ig_Carrier f, pp_divmas p                                            
ig_winvhd a                                              
INNER JOIN ig_winvdt b ON b.DIVCODE = a.DIVCODE AND b.INV_TYPE = a.INV_TYPE AND b.INVONO = a.INVONO                
INNER JOIN PP_DIVMAS pd ON pd.DIVCODE = a.DIVCODE                
left JOIN IG_INVTYPE INVTYPE ON INVTYPE.DIVCODE=a.DIVCODE AND INVTYPE.INV_TYPE=a.INV_TYPE  AND  INVTYPE.DIVCODE =  pd.divcode                
left join ig_scraptype t ON b.PROD_CODE=t.scrtyp AND b.DIVCODE=t.DIVCODE                   
left JOIN ig_HSNCODE hsn ON hsn.CODE=b.HSN  AND  hsn.CODE = t.hsn                   
INNER JOIN FA_SLMAS f ON f.slcode=a.PARTY_CODE                
LEFT OUTER JOIN FA_SLMAS L ON L.slcode=a.party_CODE                
left JOIN ig_state fst  ON fst.gststatecode=f.gststatecode                 
LEFT OUTER JOIN IG_BANK k ON  k.BANK_CODE = a.BANK                  
left JOIN IG_AREA area ON area.AREA_CODE=a.despatch_to                   
left outer join ig_carrier car on car.carrier_code =a.CARR_CODE                
LEFT OUTER JOIN IG_NOTIFY n ON n.NOTIFY_CODE=a.CEX_INV_TYPE                   
WHERE  a.divcode = @divcode and a.INVONO = @INV_NO and a.INV_TYPE = @INV_TYPE                
END
GO
