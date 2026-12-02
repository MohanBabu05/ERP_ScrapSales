/*
    KSP_SpinRiseScrapSales_Unit_Delete
    Scrap Sales > Setup > Unit (legacy VB6 Unit.frm, ModuleMenu mnuUnit, module 15).
    Table dbo.ig_PackType - shared by every division (no division column).

    Replaces the VB inline Delete:  delete from ig_PackType where Pack_type = '<code>'
    VB relied on the database refusing the delete when the unit is referenced (foreign key,
    e.g. ig_ConvertHd). This procedure does the same: it catches the foreign-key error (547)
    and returns BLOCKED with Spinrise's wording "This Unit cannot be deleted because other records use it."

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes a row):  EXEC KSP_SpinRiseScrapSales_Unit_Delete @Code = 'Z'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: refused when products, sales orders, packing advices, packing entries or invoices use the Unit.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Unit_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Unit_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Unit_Delete
    @Code VARCHAR(5)
AS
BEGIN
    SET NOCOUNT ON;

    SET @Code = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));

    IF NOT EXISTS (SELECT 1 FROM dbo.ig_PackType WHERE PACK_TYPE = @Code)
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    -- ig_PackType is shared by every division.
    IF EXISTS (SELECT 1 FROM dbo.ig_product WHERE PACK_TYPE = @Code)
       OR EXISTS (SELECT 1 FROM dbo.ig_bodt WHERE PACK_TYPE = @Code)
       OR EXISTS (SELECT 1 FROM dbo.IG_PackingAdvise WHERE pack_type = @Code)
       OR EXISTS (SELECT 1 FROM dbo.ig_packhd WHERE pack_type = @Code)
       OR EXISTS (SELECT 1 FROM dbo.ig_invdt WHERE Pack_Type = @Code)
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST('This Unit cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    BEGIN TRY
        DELETE FROM dbo.ig_PackType WHERE PACK_TYPE = @Code;
        SELECT 'DELETED' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
    END TRY
    BEGIN CATCH
        IF ERROR_NUMBER() = 547
            SELECT 'BLOCKED' AS Status,
                   CAST('This Unit cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        ELSE
            THROW;
    END CATCH;
END
GO
