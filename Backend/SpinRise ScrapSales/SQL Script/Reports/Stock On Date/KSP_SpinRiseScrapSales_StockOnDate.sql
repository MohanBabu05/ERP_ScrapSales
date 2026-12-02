/*
    KSP_SpinRiseScrapSales_StockOnDate
    Source of the Scrap Sales > Reports > Stock on Date report:
    CrystalReportService\Reports\ScrapSales\Reports\StockOnDateReport.rpt

    Scrap stock per scrap type as on @pdate, within the financial year @yfdate .. @yldate:
        OP / CLOSSTK = receipts + adjustments - sales from @yfdate up to @pdate
        CloseVal     = receipt value + adjustment value - sales value
    Same calculation as the existing ERP 7.4 procedure Ksp_ScrapStockonDate (plus the heading
    columns div_unitname and Tit that the report prints), with
    three corrections:
      - the division is taken from @divcode (the old procedure always read division '01');
      - Div_Printname comes from the division master (the old procedure returned a fixed name);
      - sales lines are matched on invoice type too, because invoice numbers repeat across
        invoice types (SS and SG share 25000011 .. 25000050 on JAT) and were counted twice.

    Change 30-Nov-2026 (QA): cancelled invoices are not sales (their scrap is back in stock); the
    quantity total is given per unit (tot_qty). Value = receipt value + adjustment value - sales value;
    the report's Rate = Value / Quantity.

    Test (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_StockOnDate '01', '2026-04-01', '2027-03-31', '2026-11-27', '', 'ZZZZZZZZZZ'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_StockOnDate', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_StockOnDate AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_StockOnDate
    @divcode VARCHAR(2),
    @yfdate  VARCHAR(10),   -- dates as 'yyyy-MM-dd' text: the report's parameters are text and its
    @yldate  VARCHAR(10),   -- Title formula reads CDate({?@pdate})
    @pdate   VARCHAR(10),
    @fItem   VARCHAR(10),
    @TItem   VARCHAR(10)
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @fromDt DATE = CONVERT(DATE, @yfdate), @yearEnd DATE = CONVERT(DATE, @yldate), @asOn DATE = CONVERT(DATE, @pdate);

    -- From the year start up to the end of the earlier of the "as on" date and the year end.
    DECLARE @upto DATETIME = DATEADD(DAY, 1, CAST(CASE WHEN @asOn < @yearEnd THEN @asOn ELSE @yearEnd END AS DATETIME));
    DECLARE @divName VARCHAR(100), @unitName VARCHAR(100);
    SELECT TOP 1 @divName = ISNULL(DIV_PRINTNAME, DIVNAME), @unitName = ISNULL(DIV_UNITNAME, '')
    FROM dbo.pp_divmas WHERE DIVCODE = @divcode;

    -- The report prints Div_Printname, div_unitname and Tit (its heading line).
    SELECT
        x.SCRTYP, x.scrdesc, x.UOM,
        (SUM(x.REC) + SUM(x.Ajt)) - SUM(x.ISS) AS OP,
        @divName AS Div_Printname,
        @unitName AS div_unitname,
        'Stock on Date ' + CONVERT(VARCHAR(10), @asOn, 3) AS Tit,
        (SUM(x.REC) + SUM(x.Ajt)) - SUM(x.ISS) AS CLOSSTK,
        SUM(x.RecVal) + SUM(x.AdjVal) - SUM(x.IssVal) AS CloseVal
    INTO #stock
    FROM (
        SELECT b.SCRTYP, c.scrdesc, c.UOM, SUM(ISNULL(b.QTY, 0)) AS REC, 0 AS ISS, 0 AS Ajt,
               SUM(ISNULL(b.[Value], 0)) AS RecVal, 0 AS IssVal, 0 AS AdjVal
        FROM dbo.IG_WRECDT b
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.SCRTYP = c.SCRTYP
        WHERE b.DIVCODE = @divcode AND b.RECPTDT >= @fromDt AND b.RECPTDT < @upto
          AND c.SCRTYP >= @fItem AND c.SCRTYP <= @TItem AND b.qty > 0
        GROUP BY b.SCRTYP, c.scrdesc, c.UOM
        UNION ALL
        SELECT b.PROD_CODE, c.scrdesc, c.UOM, 0, SUM(b.qty), 0, 0, SUM(ISNULL(b.AMOUNT, 0)), 0
        FROM dbo.ig_winvhd a
        INNER JOIN dbo.ig_winvdt b ON a.divcode = b.divcode AND a.INVONO = b.INVONO AND a.INV_TYPE = b.INV_TYPE
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.PROD_CODE = c.SCRTYP
        WHERE a.DIVCODE = @divcode AND a.invdt >= @fromDt AND a.invdt < @upto
          AND ISNULL(a.cancelled, 'N') <> 'Y'
          AND c.SCRTYP >= @fItem AND c.SCRTYP <= @TItem
        GROUP BY b.PROD_CODE, c.scrdesc, c.UOM
        UNION ALL
        SELECT b.Scrap, c.scrdesc, c.UOM, 0, 0, SUM(b.qty), 0, 0, 0
        FROM dbo.ig_wadustment b
        INNER JOIN dbo.IG_SCRAPTYPE c ON b.divcode = c.divcode AND b.Scrap = c.SCRTYP
        WHERE b.DIVCODE = @divcode AND b.[date] >= @fromDt AND b.[date] < @upto
          AND c.SCRTYP >= @fItem AND c.SCRTYP <= @TItem AND b.qty > 0
        GROUP BY b.Scrap, c.scrdesc, c.UOM
    ) x
    GROUP BY x.SCRTYP, x.scrdesc, x.UOM;

    SELECT s.*,
           CAST(STUFF((SELECT CHAR(10) + FORMAT(SUM(q.CLOSSTK), 'N3', 'en-IN') + ' ' + UPPER(RTRIM(q.UOM))
                       FROM #stock q GROUP BY UPPER(RTRIM(q.UOM)) ORDER BY UPPER(RTRIM(q.UOM))
                       FOR XML PATH(''), TYPE).value('.', 'VARCHAR(500)'), 1, 1, '') AS VARCHAR(500)) AS tot_qty
    FROM #stock s
    ORDER BY s.SCRTYP;
END
GO
