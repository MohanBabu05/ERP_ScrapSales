/*
    KSP_SpinRiseScrapSales_InvoiceGroup_Add
    Scrap Sales > Setup > Invoice Group (legacy VB6 cexInvType.frm, ModuleMenu mnucex, module 15).
    Table dbo.IG_CEXINVTYPE - one set per division.

    Replaces the VB inline Add:
      duplicate check : "This Code already defined"
      save            : recordset AddNew of divcode, CEX_INVTYPE, DESCRIPTION, PRODUCT_CAT, user_id, entdate
      number control  : INSERT INTO IG_DOCCONTROL VALUES(divcode, YearNo, 'E', code, description, 1, 0, 0, 0, 0, '0', 0)
    YearNo is the VB login's year: SELECT YEAR_CODE FROM IG_TRANYEAR WHERE <today> BETWEEN START_DATE AND END_DATE.
    The IG_DOCCONTROL insert names its columns (the VB relied on column order).
    Business rules from VB: ID (2) and description required, stored upper-case;
    Product Category C / N / S / A. Messages follow Spinrise's Setup wording, "ID" for "Code".

    Test (writes rows):  EXEC KSP_SpinRiseScrapSales_InvoiceGroup_Add @DivCode='01', @Code='ZZ',
                             @Description='TEST GROUP', @ProductCat='C', @UserId='KSL'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_InvoiceGroup_Add', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceGroup_Add AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_InvoiceGroup_Add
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

    IF @DivCode = ''                          BEGIN RAISERROR('Division is required.', 16, 1); RETURN; END;
    IF @Code = ''                             BEGIN RAISERROR('Invoice Group ID is required.', 16, 1); RETURN; END;
    IF LEN(@Code) > 2                         BEGIN RAISERROR('Invoice Group ID cannot exceed 2 characters.', 16, 1); RETURN; END;
    IF @Description = ''                      BEGIN RAISERROR('Invoice Group Name is required.', 16, 1); RETURN; END;
    IF LEN(@Description) > 50                 BEGIN RAISERROR('Invoice Group Name cannot exceed 50 characters.', 16, 1); RETURN; END;
    IF @ProductCat NOT IN ('C', 'N', 'S', 'A') BEGIN RAISERROR('Product Category is required.', 16, 1); RETURN; END;

    IF EXISTS (SELECT 1 FROM dbo.IG_CEXINVTYPE WHERE DIVCODE = @DivCode AND CEX_INVTYPE = @Code)
    BEGIN RAISERROR('Invoice Group ID already exists.', 16, 1); RETURN; END;

    DECLARE @YearNo VARCHAR(2);
    SELECT TOP 1 @YearNo = RTRIM(CAST(YEAR_CODE AS VARCHAR(10)))
    FROM dbo.IG_TRANYEAR
    WHERE DIVCODE = @DivCode AND CAST(GETDATE() AS DATE) BETWEEN START_DATE AND END_DATE;

    IF @YearNo IS NULL
    BEGIN RAISERROR('Year Number is not defined for today''s date.', 16, 1); RETURN; END;

    BEGIN TRY
        BEGIN TRANSACTION;

        INSERT INTO dbo.IG_CEXINVTYPE (DIVCODE, CEX_INVTYPE, DESCRIPTION, PRODUCT_CAT, USER_ID, ENTDATE)
        VALUES (@DivCode, @Code, @Description, @ProductCat, @UserId, CAST(GETDATE() AS DATE));

        IF NOT EXISTS (SELECT 1 FROM dbo.IG_DOCCONTROL
                       WHERE DIVCODE = @DivCode AND YEAR_NO = @YearNo AND DOC_TYPE = 'E' AND DOC_REF = @Code)
            INSERT INTO dbo.IG_DOCCONTROL
                (DIVCODE, YEAR_NO, DOC_TYPE, DOC_REF, DESCRIPTION, START_NO, LAST_NO,
                 DocNoGrp, Cex_LastNo, CexNoGrp, DIVGRP, DIVLASTNO)
            VALUES
                (@DivCode, @YearNo, 'E', @Code, @Description, 1, 0,
                 0, 0, 0, '0', 0);

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;
END
GO
