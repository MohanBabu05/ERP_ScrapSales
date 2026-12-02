/*
    KSP_SpinRiseScrapSales_InvoiceGroup_Delete
    Scrap Sales > Setup > Invoice Group (legacy VB6 cexInvType.frm, ModuleMenu mnucex, module 15).
    Table dbo.IG_CEXINVTYPE - one set per division.

    Replaces the VB inline Delete:
      delete from ig_cexinvtype where ... CEX_INVTYPE = '<code>'
      delete from IG_DOCCONTROL where doc_type = 'E' AND doc_ref = '<code>'
    The VB's IG_DOCCONTROL delete had no division filter (it removed every division's number
    control rows for the code); here both deletes are limited to the logged-in division.
    The delete is refused while an Invoice Type of the division refers to the group
    (IG_INVTYPE.CEX_REF_CY / CEX_REF_CSY / CEX_REF_NCSY) or an invoice uses it (ig_invhd.CEX_INV_TYPE).

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes rows):  EXEC KSP_SpinRiseScrapSales_InvoiceGroup_Delete @DivCode='01', @Code='ZZ'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: refused when scrap invoices (ig_winvhd) use the Invoice Group.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_InvoiceGroup_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceGroup_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceGroup_Delete
    @DivCode VARCHAR(5),
    @Code    VARCHAR(10)
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @Code    = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));

    IF NOT EXISTS (SELECT 1 FROM dbo.IG_CEXINVTYPE WHERE DIVCODE = @DivCode AND CEX_INVTYPE = @Code)
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    IF EXISTS (SELECT 1 FROM dbo.IG_INVTYPE
               WHERE DIVCODE = @DivCode AND (CEX_REF_CY = @Code OR CEX_REF_CSY = @Code OR CEX_REF_NCSY = @Code))
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST('This Invoice Group cannot be deleted because Invoice Type records use it.' AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    IF EXISTS (SELECT 1 FROM dbo.ig_invhd WHERE DIVCODE = @DivCode AND CEX_INV_TYPE = @Code)
       OR EXISTS (SELECT 1 FROM dbo.ig_winvhd WHERE DIVCODE = @DivCode AND CEX_INV_TYPE = @Code)
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST('This Invoice Group cannot be deleted because invoices use it.' AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    BEGIN TRY
        BEGIN TRANSACTION;

        DELETE FROM dbo.IG_CEXINVTYPE WHERE DIVCODE = @DivCode AND CEX_INVTYPE = @Code;
        DELETE FROM dbo.IG_DOCCONTROL WHERE DIVCODE = @DivCode AND DOC_TYPE = 'E' AND DOC_REF = @Code;

        COMMIT TRANSACTION;
        SELECT 'DELETED' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        IF ERROR_NUMBER() = 547
            SELECT 'BLOCKED' AS Status,
                   CAST('This Invoice Group cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        ELSE
            THROW;
    END CATCH;
END
GO
