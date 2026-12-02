/*
    KSP_SpinRiseScrapSales_Outpass_Print
    Outward Gate Pass print: CrystalReportService\Reports\ScrapSales\Transactions\ScrapOutPassReport.rpt.
    Replaces ksp_Scrap_Outpass (still used by ERP 7.4, not changed). Same column names, with:
      - one row for each stored OutPass line, with its unit (uom);
      - inv_no = the printed invoice serial (SS/00051/25-26);
      - consignee = the invoice's Delivery Address (an invoice without one, saved in ERP 7.4, shows the
        customer's address). The header shows it when the pass has one consignee; consignee_line lists
        it for each invoice;
      - uom_totals = the quantity total of each unit (quantities of different units are never added).

    Test (read-only):  EXEC dbo.KSP_SpinRiseScrapSales_Outpass_Print '01', '34', '2026-02-23'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Outpass_Print', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Print AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Outpass_Print
    @Divcode VARCHAR(3),
    @Docno   VARCHAR(10),
    @Docdt   VARCHAR(15)          -- yyyy-MM-dd
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @Date DATE = CONVERT(DATE, @Docdt);

    -- The lines of the pass with their invoice and consignee.
    SELECT TRY_CAST(d.Sno AS INT) AS Sno,
           ISNULL(dbo.KSFN_SpinRiseScrapSales_PrintedSerial(d.inv_tye, d.inv_no, v.INVDT),
                  RTRIM(d.inv_tye) + ' ' + RTRIM(d.inv_no))                                AS Serial,
           ISNULL(v.INVDT, h.inv_date)                                                     AS InvDate,
           RTRIM(ISNULL(d.product_code, ''))                                               AS ScrapCode,
           UPPER(RTRIM(ISNULL(d.UOM, '')))                                                 AS Uom,
           CAST(ISNULL(d.Kgs, 0) AS DECIMAL(15, 3))                                        AS Qty,
           RTRIM(COALESCE(NULLIF(a.cname, ''), f.slname, v.PARTY_NAME, ''))                AS CName,
           RTRIM(ISNULL(CASE WHEN a.delcode IS NOT NULL THEN a.add1 ELSE f.add1 END, ''))  AS Add1,
           RTRIM(ISNULL(CASE WHEN a.delcode IS NOT NULL THEN a.add2 ELSE f.add2 END, ''))  AS Add2,
           RTRIM(ISNULL(CASE WHEN a.delcode IS NOT NULL THEN a.add3 ELSE f.add3 END, ''))  AS Add3,
           RTRIM(ISNULL(CASE WHEN a.delcode IS NOT NULL THEN a.city ELSE f.city END, ''))  AS City,
           RTRIM(ISNULL(CASE WHEN a.delcode IS NOT NULL THEN a.pin ELSE f.pin END, ''))    AS Pin,
           RTRIM(ISNULL(CASE WHEN a.delcode IS NOT NULL THEN a.Phone ELSE f.phone1 END, '')) AS Phone1,
           CASE WHEN a.delcode IS NOT NULL THEN '' ELSE RTRIM(ISNULL(f.phone2, '')) END    AS Phone2,
           RTRIM(ISNULL(CASE WHEN a.delcode IS NOT NULL THEN a.gstinno ELSE f.gstinno END, ''))           AS Gstin,
           RTRIM(ISNULL(CASE WHEN a.delcode IS NOT NULL THEN a.gststatecode ELSE f.gststatecode END, '')) AS StateCode,
           RTRIM(ISNULL(f.country, ''))                                                    AS Country,
           RTRIM(ISNULL(s.scrdesc, ''))                                                    AS Descr,
           RTRIM(ISNULL(s.HSN, ''))                                                        AS Hsn
    INTO #line
    FROM dbo.ig_woutpasshd h
    INNER JOIN dbo.ig_woutpassdt d ON d.divcode = h.divcode AND d.doc_no = h.doc_no AND d.doc_date = h.doc_date
    OUTER APPLY (SELECT TOP 1 x.INVDT, x.PARTY_CODE, x.PARTY_NAME, x.Del_Code FROM dbo.IG_WINVHD x
                 WHERE x.DIVCODE = d.divcode AND x.INV_TYPE = d.inv_tye AND x.INVONO = d.inv_no
                 ORDER BY CASE WHEN x.INVDT >= h.inv_date AND x.INVDT < DATEADD(DAY, 1, h.inv_date) THEN 0 ELSE 1 END, x.INVDT DESC) v
    LEFT JOIN dbo.FA_SLMAS f ON f.slcode = v.PARTY_CODE
    OUTER APPLY (SELECT TOP 1 y.* FROM dbo.ig_deladd y WHERE y.slcode = v.PARTY_CODE AND y.delcode = v.Del_Code) a
    LEFT JOIN dbo.ig_scraptype s ON s.divcode = d.divcode AND s.scrtyp = d.product_code
    WHERE h.divcode = @Divcode AND h.doc_no = @Docno AND h.doc_date >= @Date AND h.doc_date < DATEADD(DAY, 1, @Date);

    DECLARE @Consignees INT =
        (SELECT COUNT(*) FROM (SELECT DISTINCT CName, Add1, Add2, Add3, City, Pin, Gstin FROM #line) x);

    DECLARE @Totals VARCHAR(500) = STUFF((SELECT CHAR(10) + FORMAT(SUM(Qty), 'N3', 'en-US') + ' ' + Uom
                                          FROM #line GROUP BY Uom ORDER BY Uom
                                          FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '');

    SELECT h.doc_no, h.doc_date, l.InvDate AS inv_date, RTRIM(ISNULL(h.Vehicle_no, '')) AS vehicle_no,
           0 AS packs, CAST(ISNULL(h.total_kgs, 0) AS DECIMAL(15, 3)) AS total_kgs,
           CAST(l.Serial AS VARCHAR(30)) AS inv_no,
           p.add1, p.add2, p.add3, p.city, p.pincode, p.phone1, p.phone2, p.fax, p.email, p.webaddr,
           p.div_printname, p.div_unitname, ar.[NAME] AS area, cr.[NAME] AS carrier, 0 AS spack_no, 0 AS epack_no,
           CAST(CASE WHEN @Consignees = 1 THEN l.CName ELSE 'AS LISTED FOR EACH INVOICE' END AS VARCHAR(100)) AS slname,
           CASE WHEN @Consignees = 1 THEN l.Add1 ELSE '' END   AS sadd1,
           CASE WHEN @Consignees = 1 THEN l.Add2 ELSE '' END   AS sadd2,
           CASE WHEN @Consignees = 1 THEN l.Add3 ELSE '' END   AS sadd3,
           CASE WHEN @Consignees = 1 THEN l.Pin ELSE '' END    AS spin,
           CASE WHEN @Consignees = 1 THEN l.City ELSE '' END   AS scity,
           CASE WHEN @Consignees = 1 THEN ISNULL(st.[NAME], '') ELSE '' END AS sstate,
           CASE WHEN @Consignees = 1 THEN l.Country ELSE '' END AS scountry,
           CASE WHEN @Consignees = 1 THEN l.Phone1 ELSE '' END AS sphone1,
           CASE WHEN @Consignees = 1 THEN l.Phone2 ELSE '' END AS sphone2,
           0 AS invpacks, l.Qty AS invkgs, 0 AS lotcode, l.Descr AS [description],
           p.div_logo, p.mark_mail, p.iso_logo, p.cinno, p.gstinno,
           CASE WHEN @Consignees = 1 THEN l.Gstin ELSE '' END     AS sup_gstinno,
           CASE WHEN @Consignees = 1 THEN l.StateCode ELSE '' END AS sup_stcode,
           l.Hsn AS hsn, '' AS abbr,
           l.Uom AS uom,
           CAST(@Totals AS VARCHAR(500)) AS uom_totals,
           CAST(CONCAT('Consignee: ', l.CName,
                       CASE WHEN l.Add1 <> '' THEN ', ' + l.Add1 ELSE '' END,
                       CASE WHEN l.Add2 <> '' THEN ', ' + l.Add2 ELSE '' END,
                       CASE WHEN l.Add3 <> '' THEN ', ' + l.Add3 ELSE '' END,
                       CASE WHEN l.City <> '' THEN ', ' + l.City ELSE '' END,
                       CASE WHEN l.Pin <> '' THEN ' - ' + l.Pin ELSE '' END,
                       CASE WHEN st.[NAME] IS NOT NULL THEN ', ' + RTRIM(st.[NAME]) + ' (' + l.StateCode + ')' ELSE '' END,
                       CASE WHEN l.Gstin <> '' THEN '. GSTIN ' + l.Gstin ELSE '' END) AS VARCHAR(500)) AS consignee_line
    FROM dbo.ig_woutpasshd h
    INNER JOIN #line l ON 1 = 1
    INNER JOIN dbo.pp_divmas p ON p.divcode = h.divcode
    LEFT JOIN dbo.ig_area ar ON ar.area_code = h.area_code
    LEFT JOIN dbo.ig_carrier cr ON cr.carrier_code = h.carrier_code
    OUTER APPLY (SELECT TOP 1 x.[NAME] FROM dbo.IG_STATE x WHERE x.gststatecode = l.StateCode) st
    WHERE h.divcode = @Divcode AND h.doc_no = @Docno AND h.doc_date >= @Date AND h.doc_date < DATEADD(DAY, 1, @Date)
    ORDER BY l.Serial, l.Sno;
END
GO
