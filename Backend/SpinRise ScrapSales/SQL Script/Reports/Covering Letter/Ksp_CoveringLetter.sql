/*
    Ksp_CoveringLetter
    Source of the Scrap Sales > Reports > Covering Letter report:
    CrystalReportService\Reports\ScrapSales\Reports\CoveringLetterReport.rpt
    (parameters @Divcode = logged-in division, @Invno, @Invtype = the selected invoice).

    The report is bound to this procedure BY NAME and reads exactly these columns, so the
    existing ERP 7.4 name and column list are kept as they are.

    Source: the existing procedure from the SKS database (missing on JAT, checked 27-Nov-2026).
    On a database that already has it, running this replaces it with the same columns.

    Test (read-only):  EXEC dbo.Ksp_CoveringLetter '01', '25000001', 'SS'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.Ksp_CoveringLetter', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.Ksp_CoveringLetter AS RETURN 0;');
GO

ALTER PROCEDURE dbo.Ksp_CoveringLetter
    @Divcode VARCHAR(2),
    @Invno   VARCHAR(10),
    @Invtype VARCHAR(3)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        pd.DIVCODE AS p_DIVCODE, pd.DIVNAME AS p_DIVNAME, pd.cinno AS p_cinno, pd.ADD1 AS p_ADD1, pd.ADD2 AS p_ADD2,
        pd.ADD3 AS p_ADD3, pd.CITY AS p_CITY, pd.statename AS p_state,
        pd.PINCODE AS p_PINCODE, pd.PHONE1 AS p_PHONE1, pd.PHONE2 AS p_PHONE2, pd.FAX AS p_FAX, pd.mark_mail AS p_EMAIL,
        pd.WEBADDR AS p_WEBADDR, pd.CGSTDT AS p_CGSTDT, pd.CGST AS p_CGST, pd.RANGE AS p_RANGE, pd.DIVISION AS p_DIVISION,
        pd.COMM_CODE AS p_COMM_CODE, pd.PAN AS p_PAN, pd.TINNO AS p_TINNO, pd.ecc AS p_ecc, pd.DIVNAME, pd.DIV_PRINTNAME,
        pd.DIV_UNITNAME, pd.DIV_LOGO, pd.gstinno AS p_gstinno,
        pd.gststatecode AS p_gststcode, f.gstinno AS f_gstinno, f.gststatecode AS f_gststatecode, pd.COLLECTORATE,
        t.scrdesc AS prod_desc, LEFT(hsn.code, 4) AS hsn, t.hsn AS item_hsn, hsn.DESCRIPTION,
        a.INV_TYPE, a.INVONO AS Inv_No, a.INVDT AS [Date],
        CASE WHEN a.INV_TYPE = 'SC' THEN CONVERT(VARCHAR, 'KT-' + RIGHT(a.INVONO, 3))
             ELSE CONVERT(VARCHAR, CONVERT(NUMERIC, RIGHT(a.INVONO, 5))) END AS inv_noPrefix,
        ISNULL(pd.HODivname, '') AS ho_add1, ISNULL(pd.HOADD1, '') AS ho_add2,
        ISNULL(pd.HOADD2, '') + ',' + ISNULL(pd.HOCity, '') + '-' + ISNULL(pd.HOPin, '') + ',' + ISNULL(pd.HOState, '') AS ho_add3,
        pd.HOEmail, pd.HOPhone,
        0.00 AS cashDiscountAmt, '' AS LOTCODE,
        CASE WHEN a.rcm = 'Y' THEN 'YES' ELSE 'NO' END AS rcm,
        f.slcode AS f_slcode,
        f.slname AS f_slname, ISNULL(f.add1, '') AS f_add1, ISNULL(f.add2, '') AS f_add2, ISNULL(f.add3, '') AS f_add3, ISNULL(f.city, '') AS f_city,
        ISNULL(f.pin, '') AS f_pin, f.state AS f_stateOld, f.country AS f_country, f.tngst AS f_tngst, f.tngstdt AS f_tngstdt, f.TINNO AS f_TINNO, f.pan AS f_pan,
        b.PROD_CODE AS PRODUCT_CODE, t.UOM,
        k.NAME, k.BRANCH, k.ADD1, k.ADD2, k.ADD3, ISNULL(area.NAME, '') AS d_cname,
        ISNULL(k.IFSCCode, '') AS IFSCCode, ISNULL(k.acno, '') AS acno,
        b.rate, b.QTY AS Nett_kgs, 0 AS packs, ISNULL(b.AMOUNT, 0.00) AS itemTaxableValue, b.AMOUNT AS itemValue, a.TOTALAMT AS itemTotalAmt,
        b.CESS_AMT, b.cgstper, ISNULL(b.cgstamt, 0.00) AS cgstamt, b.sgstper, ISNULL(b.sgstamt, 0.00) AS sgstamt, b.igstper,
        ISNULL(b.igstamt, 0.00) AS igstamt, a.TAX_CODE, b.BED_PER,
        a.CEX_INV_TYPE, a.PAY_MODE, a.DEL_DATE, a.CREDIT_DAY AS crdays, a.CARR_CODE, a.LR_NUMBER AS lrno, a.LRDATE,
        f.slname AS consignee_name,
        a.PREP_TIME, a.REM_TIME, a.remarks, a.MATL_VALUE, a.BED_AMT,
        b.st_per, a.bed_amt, b.bed_per, b.AED_PER, a.AED_AMT, b.SC_PER, a.SC_AMT, a.TAX AS taxAmt, a.TOTALAMT, a.VEHICLENO AS VEHICLE_NO,
        a.EDU_CESSAMT, a.LESS_DUTY, a.CESS_AMT, a.roundoff, a.others,
        a.hs_CessAmt, a.TCs_per, a.tcs_amt, a.cgstamt AS headcgstamt, a.sgstamt AS headsgstamt, a.igstamt AS headigstamt, a.Bags_Det,
        a.carr_code, car.name AS carrier_name,
        CASE WHEN a.PAY_MODE = 'D' THEN 'Direct' WHEN a.PAY_MODE = 'A' THEN 'Demand Acceptence' WHEN a.PAY_MODE = 'P' THEN 'Demand Payment' END AS PayTerm_Desc,
        INVTYPE.invprinthead, INVTYPE.[DESCRIPTION] AS invType_description, a.REM_TIME, l.slname AS agent, '' AS po_no,
        '' AS po_date, 0 AS freight, 0 AS insurance,
        (SELECT MAX(irn_no) FROM IG_WEinvoice einv WHERE einv.divcode = a.divcode AND einv.inv_no = a.INVONO
            AND einv.inv_type = a.inv_type AND einv.date = a.INVDT AND ISNULL(einv.irn_no, '') <> '') AS irno,
        (SELECT MAX(ack_no) FROM IG_WEinvoice einv WHERE einv.divcode = a.divcode AND einv.inv_no = a.INVONO
            AND einv.inv_type = a.inv_type AND einv.date = a.INVDT AND ISNULL(einv.irn_no, '') <> '') AS ackno,
        (SELECT MAX(ack_date) FROM IG_WEinvoice einv WHERE einv.divcode = a.divcode AND einv.inv_no = a.INVONO
            AND einv.inv_type = a.inv_type AND einv.date = a.INVDT AND ISNULL(einv.irn_no, '') <> '') AS ackdt,
        (SELECT TOP 1 QrcodeImg FROM IG_WEinvoice einv WHERE einv.divcode = a.divcode AND einv.inv_no = a.INVONO
            AND einv.inv_type = a.inv_type) AS QrImg,
        CASE WHEN ISNULL(a.cons_add1, '') <> '' THEN ISNULL(a.cons_add1, '') ELSE ISNULL(f.add1, '') END AS consignee_add1,
        CASE WHEN ISNULL(a.cons_add2, '') <> '' THEN ISNULL(a.cons_add2, '') ELSE ISNULL(f.add2, '') END AS consignee_add2,
        CASE WHEN ISNULL(a.cons_add4, '') <> '' THEN ISNULL(a.cons_add4, '') ELSE ISNULL(f.add3, '') END AS consignee_add3,
        CASE WHEN ISNULL(a.cons_add3, '') <> '' THEN ISNULL(a.cons_add3, '') ELSE ISNULL(f.city, '') END AS consignee_city,
        ISNULL(f.pin, '') AS consignee_pin,
        CASE WHEN ISNULL(f.state, '') <> '' THEN ISNULL((SELECT ISNULL(dd.name, '') FROM IG_STATE dd WHERE f.GSTSTATECODE = dd.GSTSTATECODE), '')
             ELSE ISNULL(f.state, '') END AS consignee_statename,
        f.gstinno AS consignee_gstinno,
        ISNULL(fst.gststatecode, '') AS consignee_statecode,
        ISNULL(f.pan, '') AS consignee_pan,
        f.phone1 AS fphone, f.email AS femail, '' AS PrintHd, 0 AS invsno,
        'AO/CBE' AS Cto, 'VICE PRESIDENT (TECH)' AS AuthorisedSign, 0 AS teste
    FROM ig_winvhd a
    INNER JOIN ig_winvdt b ON b.DIVCODE = a.DIVCODE AND b.INV_TYPE = a.INV_TYPE AND b.INVONO = a.INVONO
    INNER JOIN PP_DIVMAS pd ON pd.DIVCODE = a.DIVCODE
    LEFT JOIN IG_INVTYPE INVTYPE ON INVTYPE.DIVCODE = a.DIVCODE AND INVTYPE.INV_TYPE = a.INV_TYPE
    LEFT JOIN ig_scraptype t ON b.PROD_CODE = t.scrtyp AND b.DIVCODE = t.DIVCODE
    LEFT JOIN ig_HSNCODE hsn ON hsn.CODE = b.HSN AND hsn.CODE = t.hsn
    INNER JOIN FA_SLMAS f ON f.slcode = a.PARTY_CODE
    LEFT JOIN FA_SLMAS l ON l.slcode = a.party_CODE
    LEFT JOIN ig_state fst ON fst.gststatecode = f.gststatecode
    LEFT JOIN IG_BANK k ON k.name = a.BANK
    LEFT JOIN IG_AREA area ON area.AREA_CODE = a.despatch_to
    LEFT JOIN ig_carrier car ON car.carrier_code = a.CARR_CODE
    WHERE a.divcode = @Divcode AND a.INVONO = @Invno AND a.INV_TYPE = @Invtype
    ORDER BY a.INVONO, b.INVSNO;
END
GO
