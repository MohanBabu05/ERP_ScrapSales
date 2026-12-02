/*
    KSP_SpinRiseScrapSales_Tax_Lookup
    Scrap Sales > Setup - Tax dropdown used by Scrap Type and Scrap Rate.
    Table dbo.ig_tax - shared by every division (no division column).

    Replaces the VB lookups:
      Scrap Type (State.frm) : Ksldesc1.table = "ig_tax"            -> every tax  (@ActiveOnly = 0)
      Scrap Rate (srate.frm) : select TAX_CODE as GST_ID, DESCRIPTION, ST_PER as GST_PER
                               from ig_tax where taxstatus = 'Y' ORDER BY DESCRIPTION  (@ActiveOnly = 1)
    TaxPer is ST_PER: Scrap Rate copies it into GST % when a GST ID is chosen.

    Test:  EXEC KSP_SpinRiseScrapSales_Tax_Lookup @ActiveOnly = 1

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: @ActiveOnly = 1 (dropdowns) returns only active taxes that are effective today.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Tax_Lookup', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Tax_Lookup AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Tax_Lookup
    @ActiveOnly BIT = 0
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        RTRIM(t.TAX_CODE)                AS Code,
        RTRIM(ISNULL(t.DESCRIPTION, '')) AS Name,
        ISNULL(t.ST_PER, 0)              AS TaxPer
    FROM dbo.ig_tax t
    WHERE ISNULL(@ActiveOnly, 0) = 0
       OR (ISNULL(t.TAXSTATUS, 'N') = 'Y'
           AND (t.efffromdt IS NULL OR t.efffromdt < DATEADD(DAY, 1, CAST(CAST(GETDATE() AS DATE) AS DATETIME)))
           AND (t.efftodate IS NULL OR t.efftodate >= CAST(CAST(GETDATE() AS DATE) AS DATETIME)))
    ORDER BY t.DESCRIPTION;
END
GO
