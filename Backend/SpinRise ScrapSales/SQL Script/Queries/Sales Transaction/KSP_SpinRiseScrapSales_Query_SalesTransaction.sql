/*
    KSP_SpinRiseScrapSales_Query_SalesTransaction
    Scrap Sales > Queries > Sales Transaction (ERP 7.4 "Scrap Invoice List" pivot, which read the
    view Vw_ScrapInvoiceDetails; that view is not on every database).

    One row for each invoice, scrap type and rate between the two invoice dates, with the quantity
    and total amount of its lines added up. (The view merged identical lines and counted their
    amount only once.) The screen groups the rows by invoice, customer or scrap type.

    Only the logged-in division and scrap customers (MasterLen.PTYPE_SCRAP).
    @Status: A = all invoices, N = not cancelled, Y = cancelled.

    Test (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_Query_SalesTransaction '01', '2025-04-01', '2026-03-31', 'A'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Query_SalesTransaction', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Query_SalesTransaction AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Query_SalesTransaction
    @DivCode  VARCHAR(2),
    @FromDate DATE,
    @ToDate   DATE,
    @Status   VARCHAR(5) = 'A'
AS
BEGIN
    SET NOCOUNT ON;

    SET @Status = UPPER(LTRIM(RTRIM(ISNULL(@Status, 'A'))));

    IF @FromDate IS NULL OR @ToDate IS NULL BEGIN RAISERROR('From Date and To Date are required.', 16, 1); RETURN; END;
    IF @FromDate > @ToDate                  BEGIN RAISERROR('From Date should not be greater than To Date.', 16, 1); RETURN; END;
    IF @Status NOT IN ('A', 'N', 'Y')       BEGIN RAISERROR('Select the invoice status.', 16, 1); RETURN; END;

    SELECT
        RTRIM(h.INV_TYPE)                                       AS InvType,
        RTRIM(h.INVONO)                                         AS InvNo,
        h.INVDT                                                 AS InvDate,
        RTRIM(ISNULL(h.PARTY_CODE, ''))                         AS PartyCode,
        RTRIM(COALESCE(f.slname, h.PARTY_NAME, ''))             AS PartyName,
        RTRIM(ISNULL(d.PROD_CODE, ''))                          AS ScrapCode,
        RTRIM(COALESCE(t.scrdesc, MAX(d.PROD_DESC), ''))        AS ScrapName,
        RTRIM(ISNULL(t.uom, ''))                                AS Uom,
        ISNULL(d.RATE, 0)                                       AS Rate,
        SUM(ISNULL(d.QTY, 0))                                   AS Qty,
        SUM(ISNULL(d.TOTALAMT, 0))                              AS TotalAmount,
        CAST(CASE WHEN ISNULL(h.cancelled, 'N') = 'Y' THEN 1 ELSE 0 END AS BIT) AS Cancelled
    FROM dbo.ig_winvhd h
    INNER JOIN dbo.ig_winvdt d ON d.DIVCODE = h.DIVCODE AND d.INV_TYPE = h.INV_TYPE AND d.INVONO = h.INVONO
    LEFT JOIN dbo.ig_scraptype t ON t.divcode = d.DIVCODE AND t.scrtyp = d.PROD_CODE
    LEFT JOIN dbo.FA_SLMAS f ON f.slcode = h.PARTY_CODE
    WHERE h.DIVCODE = @DivCode
      AND h.INVDT >= @FromDate AND h.INVDT < DATEADD(DAY, 1, @ToDate)
      AND (@Status = 'A' OR ISNULL(h.cancelled, 'N') = @Status)
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    GROUP BY h.INV_TYPE, h.INVONO, h.INVDT, h.PARTY_CODE, f.slname, h.PARTY_NAME, h.cancelled,
             d.PROD_CODE, t.scrdesc, t.uom, d.RATE
    ORDER BY h.INVONO, h.INV_TYPE, d.PROD_CODE, d.RATE;
END
GO
