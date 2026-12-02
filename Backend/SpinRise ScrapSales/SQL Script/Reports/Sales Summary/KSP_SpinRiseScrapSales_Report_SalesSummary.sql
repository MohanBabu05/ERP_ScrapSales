/*
    KSP_SpinRiseScrapSales_Report_SalesSummary
    Source of the Scrap Sales > Reports > Sales Summary (screen table + Excel), tabs:
        @GroupBy = 'PARTY'   Party-wise
        @GroupBy = 'SCRAP'   Scrap Type-wise
        @GroupBy = 'TAX'     Tax / HSN-wise (HSN and GST %)

    Same invoice selection as the Sales Day Book (ERP 7.4 procedure KSP_Scarp_SalesDaybookCust):
    ig_winvhd / ig_winvdt of the division, delivery date (DEL_DATE) in @FromDate .. @ToDate and
    @Status A = all, N = active, Y = cancelled - so every tab adds up to the Day Book:
        Taxable = line amount, CGST / SGST / IGST / TCS / Others = line values,
        Total   = Taxable + CGST + SGST + IGST + TCS + Others  (invoice round-off is not included),
        InvoiceAmount (PARTY only) = invoice totals including round-off.

    Test (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_Report_SalesSummary '01', '2025-04-01', '2026-03-31', 'PARTY', 'A'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 30-Nov-2026 (QA): result 2 = the quantity of each row per unit (Code, GstPer, Uom, Qty);
    quantities of different units are never added.

    Change 28-Nov-2026: only parties of the scrap party types (MasterLen.PTYPE_SCRAP).
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Report_SalesSummary', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_SalesSummary AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_SalesSummary
    @DivCode  VARCHAR(2),
    @FromDate DATE,
    @ToDate   DATE,
    @GroupBy  VARCHAR(5),
    @Status   CHAR(1) = 'N'
AS
BEGIN
    SET NOCOUNT ON;

    SET @GroupBy = UPPER(LTRIM(RTRIM(ISNULL(@GroupBy, ''))));
    IF @GroupBy NOT IN ('PARTY', 'SCRAP', 'TAX') BEGIN RAISERROR('Select the summary type.', 16, 1); RETURN; END;
    IF @Status NOT IN ('A', 'N', 'Y')            BEGIN RAISERROR('Select the invoice status.', 16, 1); RETURN; END;
    IF @FromDate > @ToDate                       BEGIN RAISERROR('From Date should not be greater than To Date.', 16, 1); RETURN; END;

    SELECT
        CASE @GroupBy WHEN 'PARTY' THEN RTRIM(h.PARTY_CODE)
                      WHEN 'SCRAP' THEN RTRIM(d.PROD_CODE)
                      ELSE RTRIM(ISNULL(d.HSN, '')) END                                    AS Code,
        CASE @GroupBy WHEN 'PARTY' THEN RTRIM(ISNULL(f.slname, h.PARTY_NAME))
                      WHEN 'SCRAP' THEN RTRIM(ISNULL(s.scrdesc, ''))
                      ELSE RTRIM(ISNULL(hs.description, '')) END                           AS [Name],
        -- PARTY: GST Number; SCRAP / TAX: unit of measure.
        CASE @GroupBy WHEN 'PARTY' THEN RTRIM(ISNULL(f.gstinno, ''))
                      ELSE RTRIM(ISNULL(s.uom, '')) END                                    AS Extra,
        CASE @GroupBy WHEN 'TAX' THEN ISNULL(d.cgstper, 0) + ISNULL(d.sgstper, 0) + ISNULL(d.igstper, 0) END AS GstPer,
        h.DIVCODE, h.INV_TYPE, h.INVONO, h.TOTALAMT,
        UPPER(RTRIM(ISNULL(s.uom, '')))                                            AS Uom,
        ISNULL(d.QTY, 0)      AS Qty,
        ISNULL(d.AMOUNT, 0)   AS Taxable,
        ISNULL(d.CGSTAMT, 0)  AS Cgst,
        ISNULL(d.SGSTAMT, 0)  AS Sgst,
        ISNULL(d.IGSTAMT, 0)  AS Igst,
        ISNULL(d.tcs_amt, 0)  AS Tcs,
        ISNULL(d.others, 0)   AS Others
    INTO #lines
    FROM dbo.ig_winvhd h
    INNER JOIN dbo.ig_winvdt d ON d.DIVCODE = h.DIVCODE AND d.INV_TYPE = h.INV_TYPE AND d.INVONO = h.INVONO
    LEFT JOIN dbo.ig_scraptype s ON s.divcode = d.DIVCODE AND s.scrtyp = d.PROD_CODE
    LEFT JOIN dbo.fa_slmas f ON f.slcode = h.PARTY_CODE
    LEFT JOIN dbo.ig_hsncode hs ON RTRIM(hs.code) = RTRIM(d.HSN)
    WHERE h.DIVCODE = @DivCode
      AND h.DEL_DATE >= @FromDate AND h.DEL_DATE < DATEADD(DAY, 1, @ToDate)
      AND (@Status = 'A' OR ISNULL(h.cancelled, 'N') = @Status)
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0);

    -- Each invoice's header total counted once (PARTY).
    ;WITH inv AS (
        SELECT Code, SUM(TOTALAMT) AS InvoiceAmount
        FROM (SELECT DISTINCT Code, DIVCODE, INV_TYPE, INVONO, TOTALAMT FROM #lines) i
        GROUP BY Code
    )
    SELECT
        l.Code, l.[Name], l.Extra, l.GstPer,
        COUNT(DISTINCT l.INV_TYPE + '|' + l.INVONO)   AS Invoices,
        SUM(l.Qty)     AS Qty,
        SUM(l.Taxable) AS Taxable,
        SUM(l.Cgst)    AS Cgst,
        SUM(l.Sgst)    AS Sgst,
        SUM(l.Igst)    AS Igst,
        SUM(l.Tcs)     AS Tcs,
        SUM(l.Others)  AS Others,
        SUM(l.Taxable + l.Cgst + l.Sgst + l.Igst + l.Tcs + l.Others) AS Total,
        CASE @GroupBy WHEN 'PARTY' THEN MAX(inv.InvoiceAmount) END   AS InvoiceAmount
    FROM #lines l
    LEFT JOIN inv ON inv.Code = l.Code
    GROUP BY l.Code, l.[Name], l.Extra, l.GstPer
    ORDER BY l.Code, l.GstPer, l.Extra;

    SELECT Code, Extra, GstPer, Uom, SUM(Qty) AS Qty
    FROM #lines
    GROUP BY Code, Extra, GstPer, Uom
    ORDER BY Code, GstPer, Extra, Uom;
END
GO
