/*
    KSP_SpinRiseScrapSales_ScrapType_Delete
    Scrap Sales > Setup > Scrap Type (legacy VB6 State.frm, ModuleMenu srtype, module 15).
    Table dbo.ig_scraptype - one set per division.

    Replaces the VB inline Delete:
      delete from ig_scraptype where scrtyp = '<id>' and divcode = '<division>'
      on error -> "This Scrap code cannot be deleted as dependencies exist"
    ig_scraptype has no foreign keys, so the procedure checks the tables that store a Scrap Type
    and refuses the delete while any of them use it: ig_scraprate (Scrap Rate) and IG_WRECDT of the
    division; scrprecpt / stkscrp (scrap receipts and stock - no division column, matched by ID).

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes a row):  EXEC KSP_SpinRiseScrapSales_ScrapType_Delete @DivCode='01', @Code='S99999'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: refused when scrap invoices (ig_winvdt) or stock adjustments (ig_wadustment) use the Scrap Type.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ScrapType_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapType_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapType_Delete
    @DivCode VARCHAR(5),
    @Code    VARCHAR(10)
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @Code    = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));

    DECLARE @Message VARCHAR(200) = NULL;

    IF NOT EXISTS (SELECT 1 FROM dbo.ig_scraptype WHERE divcode = @DivCode AND scrtyp = @Code)
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    IF EXISTS (SELECT 1 FROM dbo.ig_scraprate WHERE divcode = @DivCode AND scrtyp = @Code)
        SET @Message = 'This Scrap Type cannot be deleted because Scrap Rate records use it.';
    ELSE IF EXISTS (SELECT 1 FROM dbo.IG_WRECDT WHERE divcode = @DivCode AND scrtyp = @Code)
         OR EXISTS (SELECT 1 FROM dbo.scrprecpt WHERE scrtyp = @Code)
        SET @Message = 'This Scrap Type cannot be deleted because scrap receipts use it.';
    ELSE IF EXISTS (SELECT 1 FROM dbo.ig_winvdt WHERE DIVCODE = @DivCode AND PROD_CODE = @Code)
        SET @Message = 'This Scrap Type cannot be deleted because scrap invoices use it.';
    ELSE IF EXISTS (SELECT 1 FROM dbo.ig_wadustment WHERE divcode = @DivCode AND Scrap = @Code)
        SET @Message = 'This Scrap Type cannot be deleted because scrap stock adjustments use it.';
    ELSE IF EXISTS (SELECT 1 FROM dbo.stkscrp WHERE SCRTYP = @Code)
        SET @Message = 'This Scrap Type cannot be deleted because scrap stock records use it.';

    IF @Message IS NOT NULL
    BEGIN
        SELECT 'BLOCKED' AS Status, @Message AS Message;
        RETURN;
    END;

    BEGIN TRY
        DELETE FROM dbo.ig_scraptype WHERE divcode = @DivCode AND scrtyp = @Code;
        SELECT 'DELETED' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
    END TRY
    BEGIN CATCH
        IF ERROR_NUMBER() = 547
            SELECT 'BLOCKED' AS Status,
                   CAST('This Scrap Type cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        ELSE
            THROW;
    END CATCH;
END
GO
