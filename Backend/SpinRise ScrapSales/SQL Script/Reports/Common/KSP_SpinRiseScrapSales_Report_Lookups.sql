/*
    Filter lists of the Scrap Sales > Reports screen (one procedure per list, all read-only):

      KSP_SpinRiseScrapSales_Report_InvoiceTypes    invoice types that have invoices in the period
      KSP_SpinRiseScrapSales_Report_InvoiceNumbers  invoices of one invoice type in the period
      KSP_SpinRiseScrapSales_Report_PrintTypes      print copies (ORIGINAL FOR BUYER, ...) of the division
      KSP_SpinRiseScrapSales_Report_Parties         parties invoiced in the period
      KSP_SpinRiseScrapSales_Report_Departments     departments of the division
      KSP_SpinRiseScrapSales_Report_DivisionHeader  division print name + unit name for the report headings

    The scrap type list reuses KSP_SpinRiseScrapSales_ScrapType_GetList (Setup).
    Same lists the existing ERP 7.4 report screens loaded with inline queries; the period is the
    logged-in financial year.

    Tests (read-only):
        EXEC dbo.KSP_SpinRiseScrapSales_Report_InvoiceTypes   '01', '2025-04-01', '2026-03-31'
        EXEC dbo.KSP_SpinRiseScrapSales_Report_InvoiceNumbers '01', 'SS', '2025-04-01', '2026-03-31'
        EXEC dbo.KSP_SpinRiseScrapSales_Report_PrintTypes     '01'
        EXEC dbo.KSP_SpinRiseScrapSales_Report_Parties        '01', '2025-04-01', '2026-03-31'
        EXEC dbo.KSP_SpinRiseScrapSales_Report_Departments    '01'
        EXEC dbo.KSP_SpinRiseScrapSales_Report_DivisionHeader '01'

    Re-runnable: creates a stub only when a procedure is missing, then ALTERs it.

    Change 30-Nov-2026 (QA): the invoice numbers carry their printed serial
    (needs KSFN_SpinRiseScrapSales_PrintedSerial).

    Change 28-Nov-2026: only parties of the scrap party types (MasterLen.PTYPE_SCRAP).
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Report_InvoiceTypes', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_InvoiceTypes AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_InvoiceTypes
    @DivCode  VARCHAR(2),
    @FromDate DATE,
    @ToDate   DATE
AS
BEGIN
    SET NOCOUNT ON;

    SELECT h.INV_TYPE AS Code, MAX(ISNULL(t.[DESCRIPTION], '')) AS [Name]
    FROM dbo.ig_winvhd h
    LEFT JOIN dbo.IG_INVTYPE t ON t.DIVCODE = h.DIVCODE AND t.INV_TYPE = h.INV_TYPE
    WHERE h.DIVCODE = @DivCode
      AND h.INVDT >= @FromDate AND h.INVDT < DATEADD(DAY, 1, @ToDate)
      AND LTRIM(RTRIM(ISNULL(h.INV_TYPE, ''))) <> ''
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    GROUP BY h.INV_TYPE
    ORDER BY h.INV_TYPE;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Report_InvoiceNumbers', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_InvoiceNumbers AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_InvoiceNumbers
    @DivCode  VARCHAR(2),
    @InvType  VARCHAR(10),
    @FromDate DATE,
    @ToDate   DATE
AS
BEGIN
    SET NOCOUNT ON;

    SELECT h.INVONO AS InvNo, dbo.KSFN_SpinRiseScrapSales_PrintedSerial(h.INV_TYPE, h.INVONO, h.INVDT) AS PrintedNo,
           h.INVDT AS InvDate, h.PARTY_CODE AS PartyCode,
           ISNULL(f.slname, h.PARTY_NAME) AS PartyName, h.TOTALAMT AS TotalAmount,
           CASE WHEN ISNULL(h.CANCELLED, 'N') = 'Y' THEN 'Y' ELSE 'N' END AS Cancelled
    FROM dbo.ig_winvhd h
    LEFT JOIN dbo.FA_SLMAS f ON f.slcode = h.PARTY_CODE
    WHERE h.DIVCODE = @DivCode AND h.INV_TYPE = @InvType
      AND h.INVDT >= @FromDate AND h.INVDT < DATEADD(DAY, 1, @ToDate)
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    ORDER BY h.INVONO;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Report_PrintTypes', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_PrintTypes AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_PrintTypes
    @DivCode VARCHAR(2)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT DISTINCT [DESCRIPTION] AS [Name]
    FROM dbo.WVG_PRINTTYPE
    WHERE DIVCODE = @DivCode AND LTRIM(RTRIM(ISNULL([DESCRIPTION], ''))) <> ''
    ORDER BY [DESCRIPTION];
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Report_Parties', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_Parties AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_Parties
    @DivCode  VARCHAR(2),
    @FromDate DATE,
    @ToDate   DATE
AS
BEGIN
    SET NOCOUNT ON;

    SELECT h.PARTY_CODE AS Code, MAX(ISNULL(f.slname, h.PARTY_NAME)) AS [Name]
    FROM dbo.ig_winvhd h
    LEFT JOIN dbo.FA_SLMAS f ON f.slcode = h.PARTY_CODE
    WHERE h.DIVCODE = @DivCode
      AND h.INVDT >= @FromDate AND h.INVDT < DATEADD(DAY, 1, @ToDate)
      AND ISNULL(h.PARTY_CODE, '') <> ''
      AND EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(h.PARTY_CODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    GROUP BY h.PARTY_CODE
    ORDER BY h.PARTY_CODE;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Report_Departments', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_Departments AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_Departments
    @DivCode VARCHAR(2)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT DEPCODE AS Code, MAX(DEPNAME) AS [Name]
    FROM dbo.IN_DEP
    WHERE DIVCODE = @DivCode
    GROUP BY DEPCODE
    ORDER BY DEPCODE;
END
GO

IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Report_DivisionHeader', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_DivisionHeader AS RETURN 0;');
GO

-- Division name and unit name printed in the report headings (Receipt and Stock reports:
-- formulas div and UNIT).
ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Report_DivisionHeader
    @DivCode VARCHAR(2)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT TOP 1 ISNULL(DIV_PRINTNAME, DIVNAME) AS PrintName, ISNULL(DIV_UNITNAME, '') AS UnitName
    FROM dbo.pp_divmas
    WHERE DIVCODE = @DivCode;
END
GO
