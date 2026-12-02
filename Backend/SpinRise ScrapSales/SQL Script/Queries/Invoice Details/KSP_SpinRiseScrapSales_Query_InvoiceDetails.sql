/*
    KSP_SpinRiseScrapSales_Query_InvoiceDetails
    Scrap Sales > Queries > Invoice Details (ERP 7.4 Invoice Details screen): the invoices of one
    invoice type within an invoice number range and a customer range.

    Result 1: the invoices. Result 2: the quantity of each invoice per unit (UOM of the Scrap Type);
    quantities of different units are never added together.

    Change 29-Nov-2026 (QA): invoices of the login financial year only (invoice numbers restart
    every year); quantity per unit instead of one quantity.

    Change 30-Nov-2026 (QA): each invoice carries its printed serial (needs KSFN_SpinRiseScrapSales_PrintedSerial).

    Only the invoices of the logged-in division and of scrap customers (MasterLen.PTYPE_SCRAP).
    Cancelled invoices are listed and marked.

    Test (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_Query_InvoiceDetails '01', 'SS', '25000001', '25999999', 'D3A0001', 'D7Z9999', '2025-04-01', '2026-03-31'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Query_InvoiceDetails', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Query_InvoiceDetails AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Query_InvoiceDetails
    @DivCode   VARCHAR(2),
    @InvType   VARCHAR(10),
    @FromInvNo VARCHAR(20),
    @ToInvNo   VARCHAR(20),
    @FromParty VARCHAR(20),
    @ToParty   VARCHAR(20),
    @FromDate  DATE,
    @ToDate    DATE
AS
BEGIN
    SET NOCOUNT ON;

    SET @InvType   = UPPER(LTRIM(RTRIM(ISNULL(@InvType, ''))));
    SET @FromInvNo = UPPER(LTRIM(RTRIM(ISNULL(@FromInvNo, ''))));
    SET @ToInvNo   = UPPER(LTRIM(RTRIM(ISNULL(@ToInvNo, ''))));
    SET @FromParty = UPPER(LTRIM(RTRIM(ISNULL(@FromParty, ''))));
    SET @ToParty   = UPPER(LTRIM(RTRIM(ISNULL(@ToParty, ''))));

    IF @InvType = ''           BEGIN RAISERROR('Invoice Type is required.', 16, 1); RETURN; END;
    IF @FromInvNo = ''         BEGIN RAISERROR('From Invoice No is required.', 16, 1); RETURN; END;
    IF @ToInvNo = ''           BEGIN RAISERROR('To Invoice No is required.', 16, 1); RETURN; END;
    IF @FromParty = ''         BEGIN RAISERROR('From Customer is required.', 16, 1); RETURN; END;
    IF @ToParty = ''           BEGIN RAISERROR('To Customer is required.', 16, 1); RETURN; END;
    IF @FromInvNo > @ToInvNo   BEGIN RAISERROR('From Invoice No must be less than or equal to To Invoice No.', 16, 1); RETURN; END;
    IF @FromParty > @ToParty   BEGIN RAISERROR('From Customer ID must be less than or equal to To Customer ID.', 16, 1); RETURN; END;

    IF @FromDate IS NULL OR @ToDate IS NULL OR @FromDate > @ToDate
                               BEGIN RAISERROR('Financial year is required.', 16, 1); RETURN; END;

    SELECT
        h.INVONO, h.INV_TYPE, h.DIVCODE, h.INVDT, h.PARTY_CODE, h.PARTY_NAME, h.TOTALAMT, h.cancelled
    INTO #inv
    FROM dbo.ig_winvhd h
    WHERE h.DIVCODE = @DivCode
      AND h.INV_TYPE = @InvType
      AND h.INVDT >= @FromDate AND h.INVDT < DATEADD(DAY, 1, @ToDate)
      AND h.INVONO BETWEEN @FromInvNo AND @ToInvNo
      AND h.PARTY_CODE BETWEEN @FromParty AND @ToParty
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0);

    SELECT
        RTRIM(h.INVONO)                                          AS InvNo,
        RTRIM(h.INV_TYPE)                                        AS InvType,
        dbo.KSFN_SpinRiseScrapSales_PrintedSerial(h.INV_TYPE, h.INVONO, h.INVDT) AS PrintedNo,
        h.INVDT                                                  AS InvDate,
        RTRIM(ISNULL(h.PARTY_CODE, ''))                          AS PartyCode,
        RTRIM(COALESCE(f.slname, h.PARTY_NAME, ''))              AS PartyName,
        ISNULL(h.TOTALAMT, 0)                                    AS TotalAmount,
        CAST(CASE WHEN ISNULL(h.cancelled, 'N') = 'Y' THEN 1 ELSE 0 END AS BIT) AS Cancelled
    FROM #inv h
    LEFT JOIN dbo.FA_SLMAS f ON f.slcode = h.PARTY_CODE
    ORDER BY h.INVONO;

    SELECT RTRIM(h.INVONO)                                       AS InvNo,
           UPPER(RTRIM(ISNULL(s.UOM, '')))                       AS Uom,
           SUM(ISNULL(d.QTY, 0))                                 AS Qty
    FROM #inv h
    INNER JOIN dbo.ig_winvdt d ON d.DIVCODE = h.DIVCODE AND d.INV_TYPE = h.INV_TYPE AND d.INVONO = h.INVONO
    LEFT JOIN dbo.ig_scraptype s ON s.DIVCODE = d.DIVCODE AND s.SCRTYP = d.PROD_CODE
    GROUP BY h.INVONO, UPPER(RTRIM(ISNULL(s.UOM, '')))
    ORDER BY h.INVONO, Uom;
END
GO
