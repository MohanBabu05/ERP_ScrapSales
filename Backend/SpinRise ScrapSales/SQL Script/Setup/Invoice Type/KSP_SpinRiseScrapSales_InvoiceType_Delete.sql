/*
    KSP_SpinRiseScrapSales_InvoiceType_Delete
    Scrap Sales > Setup > Invoice Type (legacy VB6 InvType.frm, ModuleMenu mnucomm, module 15).
    Table dbo.IG_INVTYPE - one set per division; number control in dbo.IG_DOCCONTROL (DOC_TYPE 'I').

    Replaces the VB inline Delete:
      delete from ig_invtype where inv_type = '<code>' and divcode = '<division>'
      delete from ig_doccontrol where DOC_REF = '<code>' and divcode = '<division>'
    The VB removed every DOC_TYPE for the reference - including the Invoice Group ('E') row when a
    group has the same ID; here only the Invoice Type's own 'I' rows are removed.
    Refused while invoices (ig_invhd) or Contract Types (IG_CONTTYPEL, foreign key) use the type.

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes rows):  EXEC KSP_SpinRiseScrapSales_InvoiceType_Delete @DivCode='01', @Code='ZZ'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: refused when scrap invoices (ig_winvhd) use the Invoice Type, so its numbering is never removed.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_InvoiceType_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceType_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceType_Delete
    @DivCode VARCHAR(5),
    @Code    VARCHAR(10)
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @Code    = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));

    IF NOT EXISTS (SELECT 1 FROM dbo.IG_INVTYPE WHERE DIVCODE = @DivCode AND INV_TYPE = @Code)
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    IF EXISTS (SELECT 1 FROM dbo.ig_invhd WHERE DIVCODE = @DivCode AND INV_TYPE = @Code)
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST('This Invoice Type cannot be deleted because invoices use it.' AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    IF EXISTS (SELECT 1 FROM dbo.ig_winvhd WHERE DIVCODE = @DivCode AND INV_TYPE = @Code)
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST('This Invoice Type cannot be deleted because scrap invoices use it.' AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    IF EXISTS (SELECT 1 FROM dbo.IG_CONTTYPEL WHERE DIVCODE = @DivCode AND INV_TYPE = @Code)
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST('This Invoice Type cannot be deleted because Contract Type records use it.' AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    BEGIN TRY
        BEGIN TRANSACTION;

        DELETE FROM dbo.IG_INVTYPE WHERE DIVCODE = @DivCode AND INV_TYPE = @Code;
        DELETE FROM dbo.IG_DOCCONTROL WHERE DIVCODE = @DivCode AND DOC_TYPE = 'I' AND DOC_REF = @Code;

        COMMIT TRANSACTION;
        SELECT 'DELETED' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        IF ERROR_NUMBER() = 547
            SELECT 'BLOCKED' AS Status,
                   CAST('This Invoice Type cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        ELSE
            THROW;
    END CATCH;
END
GO
