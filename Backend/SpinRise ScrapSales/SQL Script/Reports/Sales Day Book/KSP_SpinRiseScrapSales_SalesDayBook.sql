/*
    KSP_SpinRiseScrapSales_SalesDayBook
    Source of the Scrap Sales > Reports > Sales Day Book report:
    CrystalReportService\Reports\ScrapSales\Reports\SalesDayBookReport.rpt

    The existing ERP 7.4 procedure KSP_Scarp_SalesDaybookCust (copied from JAT, 27-Nov-2026) with one
    correction: it returned the invoice total on every line of the invoice, and the report adds that
    column for its invoice, party and grand totals, so an invoice was counted once per line
    (division 01, FY 2025-26: grand total 30,54,629 against invoices worth 19,21,599).
    Here the invoice total is returned on the first line of each invoice and 0 on the others.
    Same parameters and columns. The existing procedure is left as it is.

    @CANINVFLG: A = all, N = active, Y = cancelled.  @INVTYPE: 'ALL' or an invoice type.

    Test (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_SalesDayBook '01', '2025/04/01', '2026/03/31', 'ALL', '', 'ZZZZZZZ', 'A'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 28-Nov-2026: only parties of the scrap party types (MasterLen.PTYPE_SCRAP).
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_SalesDayBook', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_SalesDayBook AS RETURN 0;');
GO

-- Change 30-Nov-2026 (QA): inv_no is the printed serial (so two types with one number stay apart);
--                          quantity totals per unit in inv_qty, cust_qty, all_qty.
ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_SalesDayBook
    @DIVCODE   VARCHAR(10),
    @FDATE     VARCHAR(30),
    @TDATE     VARCHAR(30),
    @INVTYPE   VARCHAR(20),
    @FCUST     VARCHAR(30),
    @TCUST     VARCHAR(30),
    @CANINVFLG CHAR(1)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        x.inv_type,
        x.invono,
        x.inv_no,
        x.del_date,
        x.party_code,
        x.Cust,
        x.tinno,
        x.unit,
        x.product,
        x.prod_code,
        x.RATE_EX,
        x.matl_value,
        x.tax_amt,
        x.CGSTAMT,
        x.SGSTAMT,
        x.IGSTAMT,
        x.bed_amt,
        x.CGSTPER,
        x.SGSTPER,
        x.IGSTPER,
        x.gstinno,
        x.gststatecode,
        x.edu_cessamt,
        x.itamt,
        -- The invoice total on the first line of each invoice only, so the report's invoice, party and grand
        -- totals add each invoice once.
        CASE WHEN ROW_NUMBER() OVER (PARTITION BY x.inv_type, x.invono ORDER BY x.product, x.prod_code, x.RATE_EX, x.hsn) = 1
             THEN x.TOTALAMT ELSE 0 END AS TOTALAMT,
        x.itscamt,
        x.scamt,
        x.rnd_off,
        x.kgs,
        x.others,
        x.hsn,
        x.tcs_per,
        x.tcs_amt,
        x.div_printname,
        x.div_unitname
    INTO #book
    FROM (
        select
        a.inv_type,a.invono,
        cast(dbo.KSFN_SpinRiseScrapSales_PrintedSerial(a.inv_type,a.invono,a.invdt) as varchar(30)) as inv_no,
        a.del_date,a.party_code,d.slname as Cust,
        isnull(d.tinno,'') tinno,isnull(c.uom,'') unit,  c.scrdesc AS product,b.prod_code,b.RATE AS RATE_EX ,
        isnull(b.amount,0) as matl_value, isnull(a.tax,0) as tax_amt,sum(isnull( b.CGSTAMT,0)) as CGSTAMT ,
        sum(isnull( b.SGSTAMT,0)) as SGSTAMT , sum(isnull( b.IGSTAMT,0)) as IGSTAMT, isnull(a.bed_amt,0) as bed_amt,
        isnull(b.CGSTPER,0) as CGSTPER,isnull(b.SGSTPER,0) as SGSTPER,isnull(b.IGSTPER,0) as IGSTPER,
        isnull(d.gstinno,0) as gstinno,isnull(d.gststatecode,0) as gststatecode,ISNULL(a.edu_cessamt,0) edu_cessamt,
        isnull(a.itamt,0) as itamt,  isnull(a.totalamt,0) as TOTALAMT,
        isnull(a.itscamt,0) itscamt,isnull(a.sc_amt,0)  scamt,isnull(a.roundoff,0) as rnd_off,
        sum(isnull(b.qty,0))  as kgs ,isnull(sum(b.others),0) others,b.hsn,
        isnull(a.tcs_per,0) tcs_per,isnull(sum(b.tcs_amt),0) tcs_amt,div.div_printname,div.div_unitname
        from ig_winvhd a
        INNER  join ig_winvdt b on a.divcode=b.divcode and a.inv_type=b.inv_type  and a.invono=b.invono
        inner join IG_scraptype c  on  b.divcode=c.divcode and b.prod_code=c.scrtyp
        left join fa_slmas d on a.party_code=d.slcode
        left join pp_divmas div on div.divcode=a.divcode
        where  a.divcode=@DIVCODE and a.del_date between @FDATE  and @TDATE AND A.PARTY_CODE BETWEEN @FCUST AND @TCUST
        and (a.inv_type=@INVTYPE or 'ALL'=@INVTYPE)  and ( isnull(a.cancelled,'N')=@CANINVFLG  or 'A'=@CANINVFLG)
        and EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(a.party_code, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
        Group By b.CGSTPER ,b.hsn,b.SGSTPER,b.IGSTPER ,d.gstinno,d.gststatecode,a.inv_type,a.invono  ,
        a.del_date,a.party_code,d.slname ,c.scrdesc ,b.prod_code,b.RATE ,isnull(b.amount,0),  isnull(a.tax,0)  ,
        isnull(a.bed_amt,0) , ISNULL(a.edu_cessamt,0),isnull(a.TCS_amt,0),isnull(a.TOTALAMT,0) ,
        isnull(a.itscamt,0),  isnull(a.itamt,0),isnull(a.sc_amt,0), isnull(a.roundoff,0), d.state_code,div.state_code,
        isnull(d.tinno,''),  isnull(c.uom,''),a.totalamt,a.matl_value,b.amount,
        a.tcs_per,div.div_printname,div.div_unitname,a.invdt
    ) x;

    -- Quantities of different units are never added: the invoice, party and grand totals, one line per unit.
    SELECT b.*,
           CAST(STUFF((SELECT CHAR(10) + FORMAT(SUM(q.kgs), 'N3', 'en-US') + ' ' + UPPER(RTRIM(q.unit))
                       FROM #book q WHERE q.inv_no = b.inv_no GROUP BY UPPER(RTRIM(q.unit)) ORDER BY UPPER(RTRIM(q.unit))
                       FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '') AS VARCHAR(500)) AS inv_qty,
           CAST(STUFF((SELECT CHAR(10) + FORMAT(SUM(q.kgs), 'N3', 'en-US') + ' ' + UPPER(RTRIM(q.unit))
                       FROM #book q WHERE ISNULL(q.Cust, '') = ISNULL(b.Cust, '') GROUP BY UPPER(RTRIM(q.unit)) ORDER BY UPPER(RTRIM(q.unit))
                       FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '') AS VARCHAR(500)) AS cust_qty,
           CAST(STUFF((SELECT CHAR(10) + FORMAT(SUM(q.kgs), 'N3', 'en-US') + ' ' + UPPER(RTRIM(q.unit))
                       FROM #book q GROUP BY UPPER(RTRIM(q.unit)) ORDER BY UPPER(RTRIM(q.unit))
                       FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '') AS VARCHAR(500)) AS all_qty
    FROM #book b
    ORDER BY b.invono, b.Cust, b.inv_type, b.product, b.prod_code, b.RATE_EX, b.hsn;
END
GO
