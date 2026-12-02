/*
    KSP_SpinRiseScrapSales_Hsn_Delete
    Scrap Sales > Setup > HSN (legacy VB6 HSN.frm, ModuleMenu mnu_hsn, module 15).
    Table dbo.ig_hsncode - shared by every division (no division column).

    Replaces the VB inline Delete:
      insert into ig_setup_log_sales (..., 'HSN CODE', 'DEL', ...) select ... from ig_HSNCODE where CODE = '<code>'
      delete from ig_HSNCODE where CODE = '<code>'
      on error -> "This product is in use.Cannot delete record."
    ig_hsncode has no foreign keys, so the VB error never fired; the procedure checks the tables
    that store an HSN ID instead and refuses the delete while any of them use it:
      ig_scraptype.HSN (Scrap Type), in_scraptail.hsncode (Scrap invoices),
      IG_PRODUCT.HSN (Sales products), IN_ITEM.hsncode (Stores items).

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes a row):  EXEC KSP_SpinRiseScrapSales_Hsn_Delete @Code='99999999', @UserId='KSL', @DivCode='01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: refused when scrap sales invoices (ig_winvdt.HSN) use the HSN.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Hsn_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Hsn_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Hsn_Delete
    @Code    VARCHAR(20),
    @UserId  VARCHAR(50) = NULL,
    @DivCode VARCHAR(5)  = NULL,
    @Ip      VARCHAR(50) = NULL,
    @Host    VARCHAR(50) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @Code = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));

    DECLARE @Description VARCHAR(50);
    DECLARE @Message     VARCHAR(200) = NULL;

    SELECT @Description = RTRIM(ISNULL(description, '')) FROM dbo.ig_hsncode WHERE RTRIM(code) = @Code;

    IF @Description IS NULL
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    IF EXISTS (SELECT 1 FROM dbo.ig_scraptype WHERE RTRIM(HSN) = @Code)
        SET @Message = 'This HSN cannot be deleted because Scrap Type records use it.';
    ELSE IF EXISTS (SELECT 1 FROM dbo.ig_winvdt WHERE RTRIM(HSN) = @Code)
         OR EXISTS (SELECT 1 FROM dbo.in_scraptail WHERE RTRIM(hsncode) = @Code)
        SET @Message = 'This HSN cannot be deleted because Scrap invoices use it.';
    ELSE IF EXISTS (SELECT 1 FROM dbo.IG_PRODUCT WHERE RTRIM(HSN) = @Code)
        SET @Message = 'This HSN cannot be deleted because Product records use it.';
    ELSE IF EXISTS (SELECT 1 FROM dbo.IN_ITEM WHERE RTRIM(hsncode) = @Code)
        SET @Message = 'This HSN cannot be deleted because Item Master records use it.';

    IF @Message IS NOT NULL
    BEGIN
        SELECT 'BLOCKED' AS Status, @Message AS Message;
        RETURN;
    END;

    BEGIN TRY
        BEGIN TRANSACTION;

        INSERT INTO dbo.ig_setup_log_sales
            (Divcode, moduleNo, Trans_Module, Trans_Name, Trans_Mod, Trans_Host, Trans_IPADD,
             Trans_UserId, Trans_date, Code, Description)
        VALUES
            (@DivCode, 15, 'SCRAP SALES', 'HSN CODE', 'DEL', LEFT(@Host, 18), LEFT(@Ip, 18),
             LEFT(@UserId, 12), GETDATE(), @Code, @Description);

        DELETE FROM dbo.ig_hsncode WHERE RTRIM(code) = @Code;

        COMMIT TRANSACTION;
        SELECT 'DELETED' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        IF ERROR_NUMBER() = 547
            SELECT 'BLOCKED' AS Status,
                   CAST('This HSN cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        ELSE
            THROW;
    END CATCH;
END
GO
