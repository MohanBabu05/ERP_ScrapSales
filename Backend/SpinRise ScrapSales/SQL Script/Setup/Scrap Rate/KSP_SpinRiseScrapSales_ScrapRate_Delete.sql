/*
    KSP_SpinRiseScrapSales_ScrapRate_Delete
    Scrap Sales > Setup > Scrap Rate (legacy VB6 srate.frm, ModuleMenu srrate, module 15).
    Table dbo.IG_SCRAPRATE - one set per division; key divcode + scrtyp + from_yearmon + to_yearmon.

    Replaces the VB inline Delete:
      delete from ig_scraprate where scrtyp = '<type>' and divcode = '<division>'
             and from_yearmon = '<from>' and to_yearmon = '<to>'
      on error -> "This product is in use.Cannot delete record."  (returned here as BLOCKED)

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes a row):  EXEC KSP_SpinRiseScrapSales_ScrapRate_Delete @DivCode='01', @ScrapType='S00001',
                               @FromYearMon=202704, @ToYearMon=202803

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: refused when scrap invoices of the division exist for the Scrap Type within the rate's period.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ScrapRate_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapRate_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapRate_Delete
    @DivCode     VARCHAR(5),
    @ScrapType   VARCHAR(10),
    @FromYearMon INT,
    @ToYearMon   INT
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode   = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @ScrapType = UPPER(LTRIM(RTRIM(ISNULL(@ScrapType, ''))));

    IF NOT EXISTS (SELECT 1 FROM dbo.IG_SCRAPRATE
                   WHERE divcode = @DivCode AND scrtyp = @ScrapType
                     AND from_yearmon = @FromYearMon AND to_yearmon = @ToYearMon)
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    IF EXISTS (SELECT 1 FROM dbo.ig_winvhd h
               INNER JOIN dbo.ig_winvdt d ON d.DIVCODE = h.DIVCODE AND d.INV_TYPE = h.INV_TYPE AND d.INVONO = h.INVONO
               WHERE h.DIVCODE = @DivCode AND d.PROD_CODE = @ScrapType
                 AND YEAR(h.INVDT) * 100 + MONTH(h.INVDT) BETWEEN @FromYearMon AND @ToYearMon)
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST('This Scrap Rate cannot be deleted because scrap invoices exist in its period.' AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    BEGIN TRY
        DELETE FROM dbo.IG_SCRAPRATE
         WHERE divcode = @DivCode AND scrtyp = @ScrapType
           AND from_yearmon = @FromYearMon AND to_yearmon = @ToYearMon;
        SELECT 'DELETED' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
    END TRY
    BEGIN CATCH
        IF ERROR_NUMBER() = 547
            SELECT 'BLOCKED' AS Status,
                   CAST('This Scrap Rate cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        ELSE
            THROW;
    END CATCH;
END
GO
