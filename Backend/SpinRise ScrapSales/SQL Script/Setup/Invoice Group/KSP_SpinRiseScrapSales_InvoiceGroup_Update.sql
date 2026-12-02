/*
    KSP_SpinRiseScrapSales_InvoiceGroup_Update
    Scrap Sales > Setup > Invoice Group (legacy VB6 cexInvType.frm, ModuleMenu mnucex, module 15).
    Table dbo.IG_CEXINVTYPE - one set per division.

    Replaces the VB inline Modify: DESCRIPTION and PRODUCT_CAT are saved; the ID is locked.

    Test (changes a row):  EXEC KSP_SpinRiseScrapSales_InvoiceGroup_Update @DivCode='01', @Code='ZZ',
                               @Description='TEST GROUP 2', @ProductCat='A', @UserId='KSL'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_InvoiceGroup_Update', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceGroup_Update AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceGroup_Update
    @DivCode     VARCHAR(5),
    @Code        VARCHAR(10),
    @Description VARCHAR(100),
    @ProductCat  VARCHAR(5),
    @UserId      VARCHAR(5) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode     = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @Code        = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));
    SET @Description = UPPER(LTRIM(RTRIM(ISNULL(@Description, ''))));
    SET @ProductCat  = UPPER(LTRIM(RTRIM(ISNULL(@ProductCat, ''))));

    IF NOT EXISTS (SELECT 1 FROM dbo.IG_CEXINVTYPE WHERE DIVCODE = @DivCode AND CEX_INVTYPE = @Code)
    BEGIN RAISERROR('Invoice Group not found.', 16, 1); RETURN; END;

    IF @Description = ''                       BEGIN RAISERROR('Invoice Group Name is required.', 16, 1); RETURN; END;
    IF LEN(@Description) > 50                  BEGIN RAISERROR('Invoice Group Name cannot exceed 50 characters.', 16, 1); RETURN; END;
    IF @ProductCat NOT IN ('C', 'N', 'S', 'A') BEGIN RAISERROR('Product Category is required.', 16, 1); RETURN; END;

    UPDATE dbo.IG_CEXINVTYPE
       SET DESCRIPTION = @Description,
           PRODUCT_CAT = @ProductCat
     WHERE DIVCODE = @DivCode AND CEX_INVTYPE = @Code;
END
GO
