/*
    KSP_SpinRiseScrapSales_StockStatement
    Source of the Scrap Sales > Reports > Stock Statement report:
    CrystalReportService\Reports\ScrapSales\Reports\StockStatementReport.rpt

    Scrap stock per scrap type for @Fdate .. @Tdate:
        OP    opening  = receipts + adjustments before @Fdate - sales before @Fdate
        REC1  receipts in the period          iss1 = sales (invoices) in the period
        Ajt1  adjustments in the period       CLOS = OP + REC1 + Ajt1 - iss1
    Same calculation as the existing ERP 7.4 procedure KSP_ScrapStockStatment, which inserted the
    rows into the shared work table stkscrp before printing; here they are returned directly.

    Change 30-Nov-2026 (QA): cancelled invoices are not sales; the grand totals are given per unit
    (tot_op, tot_rec1, tot_iss1, tot_clos): quantities of different units are never added.

    @FProductCode / @TProductCode: scrap type range (ig_scraptype.scrtyp).

    Test (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_StockStatement '01', '2026-04-01', '2026-11-27', '', 'ZZZZZZZZZZ'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_StockStatement', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_StockStatement AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_StockStatement
    @Divcode      VARCHAR(2),
    @Fdate        DATE,
    @Tdate        DATE,
    @FProductCode VARCHAR(10),
    @TProductCode VARCHAR(10)
AS
BEGIN
    SET NOCOUNT ON;

    IF @Fdate > @Tdate
    BEGIN
        RAISERROR('From Date should not be greater than To Date.', 16, 1);
        RETURN;
    END

    DECLARE @TdateEnd DATETIME = DATEADD(DAY, 1, CAST(@Tdate AS DATETIME));

    SELECT
        x.SCRTYP, x.scrdesc, x.UOM,
        (SUM(x.REC) + SUM(x.Ajt)) - SUM(x.ISS) AS OP,
        SUM(x.REC1) AS REC1,
        SUM(x.iss1) AS iss1,
        (SUM(x.REC) + SUM(x.Ajt) + SUM(x.REC1) + SUM(x.Ajt1)) - (SUM(x.ISS) + SUM(x.iss1)) AS CLOS,
        SUM(x.Ajt1) AS Ajt1
    INTO #stock
    FROM (
        -- receipts before the period
        SELECT b.SCRTYP, c.scrdesc, c.UOM, SUM(ISNULL(b.QTY, 0)) AS REC, 0 AS ISS, 0 AS REC1, 0 AS iss1, 0 AS Ajt, 0 AS Ajt1
        FROM dbo.IG_WRECDT b
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.SCRTYP = c.SCRTYP
        WHERE b.DIVCODE = @Divcode AND b.RECPTDT < @Fdate
          AND c.SCRTYP >= @FProductCode AND c.SCRTYP <= @TProductCode AND b.qty > 0
        GROUP BY b.SCRTYP, c.scrdesc, c.UOM
        UNION ALL
        -- sales before the period
        SELECT b.PROD_CODE, c.scrdesc, c.UOM, 0, SUM(b.qty), 0, 0, 0, 0
        FROM dbo.ig_winvhd a
        INNER JOIN dbo.ig_winvdt b ON a.divcode = b.divcode AND a.INVONO = b.INVONO AND a.inv_type = b.inv_type
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.PROD_CODE = c.SCRTYP
        WHERE a.DIVCODE = @Divcode AND a.invdt < @Fdate AND ISNULL(a.cancelled, 'N') <> 'Y'
          AND c.SCRTYP >= @FProductCode AND c.SCRTYP <= @TProductCode
        GROUP BY b.PROD_CODE, c.scrdesc, c.UOM
        UNION ALL
        -- receipts in the period
        SELECT b.SCRTYP, c.scrdesc, c.UOM, 0, 0, SUM(ISNULL(b.QTY, 0)), 0, 0, 0
        FROM dbo.IG_WRECDT b
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.SCRTYP = c.SCRTYP
        WHERE b.DIVCODE = @Divcode AND b.RECPTDT >= @Fdate AND b.RECPTDT < @TdateEnd
          AND c.SCRTYP >= @FProductCode AND c.SCRTYP <= @TProductCode AND b.qty > 0
        GROUP BY b.SCRTYP, c.scrdesc, c.UOM
        UNION ALL
        -- sales in the period
        SELECT b.PROD_CODE, c.scrdesc, c.UOM, 0, 0, 0, SUM(b.qty), 0, 0
        FROM dbo.ig_winvhd a
        INNER JOIN dbo.ig_winvdt b ON a.divcode = b.divcode AND a.INVONO = b.INVONO AND a.inv_type = b.inv_type
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.PROD_CODE = c.SCRTYP
        WHERE a.divcode = @Divcode AND a.invdt >= @Fdate AND a.invdt < @TdateEnd AND ISNULL(a.cancelled, 'N') <> 'Y'
          AND c.SCRTYP >= @FProductCode AND c.SCRTYP <= @TProductCode
        GROUP BY b.PROD_CODE, c.scrdesc, c.UOM
        UNION ALL
        -- adjustments before the period
        SELECT b.Scrap, c.scrdesc, c.UOM, 0, 0, 0, 0, SUM(b.qty), 0
        FROM dbo.ig_wadustment b
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.Scrap = c.SCRTYP
        WHERE b.DIVCODE = @Divcode AND b.[date] < @Fdate
          AND c.SCRTYP >= @FProductCode AND c.SCRTYP <= @TProductCode AND b.qty <> 0
        GROUP BY b.Scrap, c.scrdesc, c.UOM
        UNION ALL
        -- adjustments in the period
        SELECT b.Scrap, c.scrdesc, c.UOM, 0, 0, 0, 0, 0, SUM(b.qty)
        FROM dbo.ig_wadustment b
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.Scrap = c.SCRTYP
        WHERE b.DIVCODE = @Divcode AND b.[date] >= @Fdate AND b.[date] < @TdateEnd
          AND c.SCRTYP >= @FProductCode AND c.SCRTYP <= @TProductCode AND b.qty > 0
        GROUP BY b.Scrap, c.scrdesc, c.UOM
    ) x
    GROUP BY x.SCRTYP, x.scrdesc, x.UOM
    HAVING (SUM(x.REC) + SUM(x.Ajt)) - SUM(x.ISS) > 0 OR SUM(x.REC1) > 0 OR SUM(x.iss1) > 0;

    SELECT s.*,
           CAST(STUFF((SELECT CHAR(10) + FORMAT(SUM(q.OP), 'N3', 'en-US') + ' ' + UPPER(RTRIM(q.UOM))
                       FROM #stock q GROUP BY UPPER(RTRIM(q.UOM)) ORDER BY UPPER(RTRIM(q.UOM))
                       FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '') AS VARCHAR(500)) AS tot_op,
           CAST(STUFF((SELECT CHAR(10) + FORMAT(SUM(q.REC1), 'N3', 'en-US') + ' ' + UPPER(RTRIM(q.UOM))
                       FROM #stock q GROUP BY UPPER(RTRIM(q.UOM)) ORDER BY UPPER(RTRIM(q.UOM))
                       FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '') AS VARCHAR(500)) AS tot_rec1,
           CAST(STUFF((SELECT CHAR(10) + FORMAT(SUM(q.iss1), 'N3', 'en-US') + ' ' + UPPER(RTRIM(q.UOM))
                       FROM #stock q GROUP BY UPPER(RTRIM(q.UOM)) ORDER BY UPPER(RTRIM(q.UOM))
                       FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '') AS VARCHAR(500)) AS tot_iss1,
           CAST(STUFF((SELECT CHAR(10) + FORMAT(SUM(q.CLOS), 'N3', 'en-US') + ' ' + UPPER(RTRIM(q.UOM))
                       FROM #stock q GROUP BY UPPER(RTRIM(q.UOM)) ORDER BY UPPER(RTRIM(q.UOM))
                       FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '') AS VARCHAR(500)) AS tot_clos
    FROM #stock s
    ORDER BY s.SCRTYP;
END
GO
