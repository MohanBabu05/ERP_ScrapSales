/*
    KSP_SpinRiseScrapSales_DeliveryAddress_Delete
    Scrap Sales > Setup > Delivery Address (legacy VB6 Deladd.frm, ModuleMenu mnu_DelAdd, module 15).
    Table dbo.ig_deladd - shared by every division; key slcode + delcode.

    Replaces the VB inline Delete:
      delete from ig_deladd where slcode = '<customer>' and Delcode = '<delivery id>'
      on error -> "This Record Cannot be deleted as Dependencies exists"
    ig_deladd has no foreign keys, so the procedure checks the order / invoice headers that carry
    a delcode for the same customer and refuses the delete while any of them use the address:
    ig_bohd, IG_RBOHD (sales orders), IG_PINVHD, IG_FBINVHD (invoices).

    Returns one row: Status = DELETED / NOTFOUND / BLOCKED, Message for BLOCKED.

    Test (deletes a row):  EXEC KSP_SpinRiseScrapSales_DeliveryAddress_Delete @SlCode='D3A0001', @DelCode='DA999'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: yarn invoices (ig_invhd.DeliveryID), knitting / weaving sales orders (KNWVG_BOHD) and
    despatch packing advices (IG_PackingAdvise, IG_RPackingAdvise) are checked too: ig_deladd is shared
    with Domestic Sales.

    Change 28-Nov-2026: only an address of a scrap customer (MasterLen.PTYPE_SCRAP) can be deleted.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_DeliveryAddress_Delete', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_DeliveryAddress_Delete AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_DeliveryAddress_Delete
    @SlCode  VARCHAR(10),
    @DelCode VARCHAR(12)
AS
BEGIN
    SET NOCOUNT ON;

    SET @SlCode  = UPPER(LTRIM(RTRIM(ISNULL(@SlCode, ''))));
    SET @DelCode = UPPER(LTRIM(RTRIM(ISNULL(@DelCode, ''))));

    -- Another module's customer is reported as not found.
    IF NOT EXISTS (SELECT 1 FROM dbo.ig_deladd WHERE slcode = @SlCode AND delcode = @DelCode)
       OR NOT EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(@SlCode, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    BEGIN
        SELECT 'NOTFOUND' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    DECLARE @Order BIT = 0, @Invoice BIT = 0, @Packing BIT = 0;

    -- Sales orders (yarn, fabric, knitting / weaving).
    IF EXISTS (SELECT 1 FROM dbo.ig_bohd WHERE RTRIM(delcode) = @DelCode)
       OR EXISTS (SELECT 1 FROM dbo.IG_RBOHD WHERE RTRIM(delcode) = @DelCode)
        SET @Order = 1;
    IF @Order = 0 AND OBJECT_ID('dbo.KNWVG_BOHD', 'U') IS NOT NULL
        EXEC sp_executesql N'IF EXISTS (SELECT 1 FROM dbo.KNWVG_BOHD WHERE RTRIM(delcode) = @DelCode) SET @Used = 1;',
             N'@DelCode VARCHAR(12), @Used BIT OUTPUT', @DelCode = @DelCode, @Used = @Order OUTPUT;

    -- Invoices (yarn, proforma, fabric).
    IF EXISTS (SELECT 1 FROM dbo.ig_invhd WHERE RTRIM(DeliveryID) = @DelCode)
       OR EXISTS (SELECT 1 FROM dbo.IG_PINVHD WHERE RTRIM(delcode) = @DelCode)
       OR EXISTS (SELECT 1 FROM dbo.IG_FBINVHD WHERE RTRIM(Delcode) = @DelCode)
        SET @Invoice = 1;

    -- Despatch packing advices.
    IF OBJECT_ID('dbo.IG_PackingAdvise', 'U') IS NOT NULL
        EXEC sp_executesql N'IF EXISTS (SELECT 1 FROM dbo.IG_PackingAdvise WHERE RTRIM(deladd) = @DelCode) SET @Used = 1;',
             N'@DelCode VARCHAR(12), @Used BIT OUTPUT', @DelCode = @DelCode, @Used = @Packing OUTPUT;
    IF @Packing = 0 AND OBJECT_ID('dbo.IG_RPackingAdvise', 'U') IS NOT NULL
        EXEC sp_executesql N'IF EXISTS (SELECT 1 FROM dbo.IG_RPackingAdvise WHERE RTRIM(deladd) = @DelCode) SET @Used = 1;',
             N'@DelCode VARCHAR(12), @Used BIT OUTPUT', @DelCode = @DelCode, @Used = @Packing OUTPUT;

    IF @Order = 1 OR @Invoice = 1 OR @Packing = 1
    BEGIN
        SELECT 'BLOCKED' AS Status,
               CAST(CASE WHEN @Order = 1 THEN 'This Delivery Address cannot be deleted because sales orders use it.'
                         WHEN @Invoice = 1 THEN 'This Delivery Address cannot be deleted because invoices use it.'
                         ELSE 'This Delivery Address cannot be deleted because despatch packing advices use it.' END AS VARCHAR(200)) AS Message;
        RETURN;
    END;

    BEGIN TRY
        DELETE FROM dbo.ig_deladd WHERE slcode = @SlCode AND delcode = @DelCode;
        SELECT 'DELETED' AS Status, CAST(NULL AS VARCHAR(200)) AS Message;
    END TRY
    BEGIN CATCH
        IF ERROR_NUMBER() = 547
            SELECT 'BLOCKED' AS Status,
                   CAST('This Delivery Address cannot be deleted because other records use it.' AS VARCHAR(200)) AS Message;
        ELSE
            THROW;
    END CATCH;
END
GO
