/*
    KSP_SpinRiseScrapSales_ProductType_Delete
    Scrap Sales > Setup > Product Type (legacy VB6 Producttype.frm, ModuleMenu mnup, module 15).
    Table dbo.ig_producttype - shared by every division (no division column).

    Replaces the VB inline Delete:
      dependency check : select count(distinct PRODUCT_TYPE) from ig_product
                         where divcode = '<division>' and PRODUCT_TYPE = '<code>'
                         -> "This product type Cannot be deleted as dependencies exist."
      delete           : delete from ig_producttype where product_type = '<code>'
    (VB showed the dependency message but then still ran the delete; the intent - refuse the
    delete - is what this procedure does.) A foreign-key error (547) is also returned as BLOCKED.

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes a row):  EXEC KSP_SpinRiseScrapSales_ProductType_Delete @Code = 'ZZ', @DivCode = '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: the products of every division are checked (the Product Type table is shared), in the
    yarn, fabric (IG_RPRODUCT) and waste (IG_WPRODUCT) product masters.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ProductType_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ProductType_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ProductType_Delete
    @Code    VARCHAR(10),
    @DivCode VARCHAR(5)
AS
BEGIN
    SET NOCOUNT ON;

    SET @Code    = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));
    SET @DivCode = LTRIM(RTRIM(ISNULL(@DivCode, '')));

    IF NOT EXISTS (SELECT 1 FROM dbo.ig_producttype WHERE PRODUCT_TYPE = @Code)
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    -- ig_producttype is shared by every division, so every division's products are checked.
    DECLARE @Used BIT = 0;
    IF EXISTS (SELECT 1 FROM dbo.ig_product WHERE PRODUCT_TYPE = @Code) SET @Used = 1;
    IF @Used = 0 AND OBJECT_ID('dbo.IG_RPRODUCT', 'U') IS NOT NULL
        EXEC sp_executesql N'IF EXISTS (SELECT 1 FROM dbo.IG_RPRODUCT WHERE PRODUCT_TYPE = @Code) SET @Used = 1;',
             N'@Code VARCHAR(10), @Used BIT OUTPUT', @Code = @Code, @Used = @Used OUTPUT;
    IF @Used = 0 AND OBJECT_ID('dbo.IG_WPRODUCT', 'U') IS NOT NULL
        EXEC sp_executesql N'IF EXISTS (SELECT 1 FROM dbo.IG_WPRODUCT WHERE PRODUCT_TYPE = @Code) SET @Used = 1;',
             N'@Code VARCHAR(10), @Used BIT OUTPUT', @Code = @Code, @Used = @Used OUTPUT;

    IF @Used = 1
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST('This Product Type cannot be deleted because Product records use it.' AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    BEGIN TRY
        DELETE FROM dbo.ig_producttype WHERE PRODUCT_TYPE = @Code;
        SELECT 'DELETED' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
    END TRY
    BEGIN CATCH
        IF ERROR_NUMBER() = 547
            SELECT 'BLOCKED' AS Status,
                   CAST('This Product Type cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        ELSE
            THROW;
    END CATCH;
END
GO
