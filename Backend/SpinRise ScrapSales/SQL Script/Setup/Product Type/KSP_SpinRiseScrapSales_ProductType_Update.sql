/*
    KSP_SpinRiseScrapSales_ProductType_Update
    Scrap Sales > Setup > Product Type (legacy VB6 Producttype.frm, ModuleMenu mnup, module 15).
    Table dbo.ig_producttype - shared by every division (no division column).

    Replaces the VB inline Modify logic: the product type is picked from the list; VB locks the
    code AND the description (ENABLCONTLS: txtfields(0) and (1) locked when not adding), so only
    Product Category, Blended, Notify and TCS % change; entdate (today) and user_id are refreshed.
    Business rules from VB: Product Category C / N / S; Blended Y / N; Notify must exist in
    ig_notify; TCS % below 100, whole number (TCS_PER DECIMAL(5,0)).

    Test (writes a row):  EXEC KSP_SpinRiseScrapSales_ProductType_Update @Code='ZZ', @ProductCat='S',
                              @Blended='Y', @NotifyCode='01', @TcsPer=1, @UserId='KSL'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ProductType_Update', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ProductType_Update AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ProductType_Update
    @Code        VARCHAR(10),
    @ProductCat  VARCHAR(5),
    @Blended     VARCHAR(5),
    @NotifyCode  VARCHAR(10),
    @TcsPer      DECIMAL(9, 2) = 0,
    @UserId      VARCHAR(5) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @Code       = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));
    SET @ProductCat = UPPER(LTRIM(RTRIM(ISNULL(@ProductCat, ''))));
    SET @Blended    = UPPER(LTRIM(RTRIM(ISNULL(@Blended, ''))));
    SET @NotifyCode = LTRIM(RTRIM(ISNULL(@NotifyCode, '')));
    SET @TcsPer     = ISNULL(@TcsPer, 0);

    IF @ProductCat NOT IN ('C', 'N', 'S') BEGIN RAISERROR('Product Category is required.', 16, 1); RETURN; END;
    IF @Blended NOT IN ('Y', 'N')        BEGIN RAISERROR('Blended is required.', 16, 1); RETURN; END;
    IF @TcsPer < 0 OR @TcsPer >= 100     BEGIN RAISERROR('TCS % must be less than 100.', 16, 1); RETURN; END;
    IF @TcsPer <> ROUND(@TcsPer, 0)      BEGIN RAISERROR('TCS % must be a whole number.', 16, 1); RETURN; END;

    IF NOT EXISTS (SELECT 1 FROM dbo.ig_notify WHERE NOTIFY_CODE = @NotifyCode)
    BEGIN RAISERROR('Notify is required.', 16, 1); RETURN; END;

    IF NOT EXISTS (SELECT 1 FROM dbo.ig_producttype WHERE PRODUCT_TYPE = @Code)
    BEGIN RAISERROR('Product Type not found.', 16, 1); RETURN; END;

    UPDATE dbo.ig_producttype
    SET PRODUCT_CAT = @ProductCat,
        BLENDED     = @Blended,
        NOTIFY_CODE = @NotifyCode,
        TCS_PER     = @TcsPer,
        USER_ID     = @UserId,
        ENTDATE     = CAST(GETDATE() AS DATE)
    WHERE PRODUCT_TYPE = @Code;
END
GO
