/*
    KSP_SpinRiseScrapSales_ProductType_Add
    Scrap Sales > Setup > Product Type (legacy VB6 Producttype.frm, ModuleMenu mnup, module 15).
    Table dbo.ig_producttype - shared by every division (no division column).

    Replaces the VB inline Add logic:
      duplicate check : SELECT PRODUCT_TYPE from ig_producttype where PRODUCT_TYPE = '<code>'
      save            : recordset AddNew of product_type, description, product_cat, blended,
                        notify_code, TCS_PER, entdate (today), user_id; the duty percentages the
                        VB form shows disabled (BED, AED, CESS, Edu.CESS, HSc CESS, EC / HSc on TCS)
                        are saved as 0, as the VB form initialised them.
    Business rules from VB: code (2) and description (45) required, stored upper-case;
    Product Category C / N / S; Blended Y / N; Notify must exist in ig_notify; TCS % below 100
    (TCS_PER is DECIMAL(5,0): whole numbers).
    Messages follow Spinrise's Setup wording.

    Test (writes a row):  EXEC KSP_SpinRiseScrapSales_ProductType_Add @Code='ZZ', @Description='TEST TYPE',
                              @ProductCat='C', @Blended='N', @NotifyCode='01', @TcsPer=0, @UserId='KSL'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ProductType_Add', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ProductType_Add AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ProductType_Add
    @Code        VARCHAR(10),
    @Description VARCHAR(100),
    @ProductCat  VARCHAR(5),
    @Blended     VARCHAR(5),
    @NotifyCode  VARCHAR(10),
    @TcsPer      DECIMAL(9, 2) = 0,
    @UserId      VARCHAR(5) = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @Code        = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));
    SET @Description = UPPER(LTRIM(RTRIM(ISNULL(@Description, ''))));
    SET @ProductCat  = UPPER(LTRIM(RTRIM(ISNULL(@ProductCat, ''))));
    SET @Blended     = UPPER(LTRIM(RTRIM(ISNULL(@Blended, ''))));
    SET @NotifyCode  = LTRIM(RTRIM(ISNULL(@NotifyCode, '')));
    SET @TcsPer      = ISNULL(@TcsPer, 0);

    IF @Code = ''                        BEGIN RAISERROR('Product Type ID is required.', 16, 1); RETURN; END;
    IF LEN(@Code) > 2                    BEGIN RAISERROR('Product Type ID cannot exceed 2 characters.', 16, 1); RETURN; END;
    IF @Description = ''                 BEGIN RAISERROR('Product Type Name is required.', 16, 1); RETURN; END;
    IF LEN(@Description) > 45            BEGIN RAISERROR('Product Type Name cannot exceed 45 characters.', 16, 1); RETURN; END;
    IF @ProductCat NOT IN ('C', 'N', 'S') BEGIN RAISERROR('Product Category is required.', 16, 1); RETURN; END;
    IF @Blended NOT IN ('Y', 'N')        BEGIN RAISERROR('Blended is required.', 16, 1); RETURN; END;
    IF @TcsPer < 0 OR @TcsPer >= 100     BEGIN RAISERROR('TCS % must be less than 100.', 16, 1); RETURN; END;
    IF @TcsPer <> ROUND(@TcsPer, 0)      BEGIN RAISERROR('TCS % must be a whole number.', 16, 1); RETURN; END;

    IF NOT EXISTS (SELECT 1 FROM dbo.ig_notify WHERE NOTIFY_CODE = @NotifyCode)
    BEGIN RAISERROR('Notify is required.', 16, 1); RETURN; END;

    IF EXISTS (SELECT 1 FROM dbo.ig_producttype WHERE PRODUCT_TYPE = @Code)
    BEGIN RAISERROR('Product Type ID already exists.', 16, 1); RETURN; END;

    INSERT INTO dbo.ig_producttype
        (PRODUCT_TYPE, DESCRIPTION, PRODUCT_CAT, BLENDED, NOTIFY_CODE, TCS_PER,
         BED_PER, AED_PER, CESS_PER, EDUCESS_PER, HSCESS_PER, ECONTCS_PER, HSONTCS_PER,
         USER_ID, ENTDATE)
    VALUES
        (@Code, @Description, @ProductCat, @Blended, @NotifyCode, @TcsPer,
         0, 0, 0, 0, 0, 0, 0,
         @UserId, CAST(GETDATE() AS DATE));
END
GO
