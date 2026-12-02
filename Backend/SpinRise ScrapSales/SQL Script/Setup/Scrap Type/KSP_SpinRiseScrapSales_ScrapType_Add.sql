/*
    KSP_SpinRiseScrapSales_ScrapType_Add
    Scrap Sales > Setup > Scrap Type (legacy VB6 State.frm, ModuleMenu srtype, module 15).
    Table dbo.ig_scraptype - one set per division.

    Replaces the VB inline Add:
      next ID : select ISNULL(max(substring(scrtyp,2,5)),0)+1 from ig_scraptype where divcode = '<division>'
                -> 'S' + 5 digits (S00001, S00002, ...)
      save    : insert into ig_scraptype(divcode, scrtyp, scrdesc, uom, scrate, tax, from_yearmon,
                to_yearmon, hsn) - empty rate / tax / year-months saved as 0, as the VB did
    Rules from VB: Scrap Name ("Enter Scrap Description"), Unit ("Enter Unit") and HSN are required;
    HSN must be 6 or 8 digits and exist in IG_HSNCODE ("Please check the HSN Code. The entered code
    does not exist in the HSN Setup."). The name is unique within the division. A Tax ID must exist
    in ig_tax; From / To Year-Month are YYYYMM (or 0) with To not before From.
    Returns one row: Code = the new Scrap Type ID.

    Test (writes a row):  EXEC KSP_SpinRiseScrapSales_ScrapType_Add @DivCode='01', @Description='TEST SCRAP',
                              @Uom='KGS', @Rate=0, @TaxCode=NULL, @FromYearMon=0, @ToYearMon=0, @Hsn='47071000', @UserId='KSL'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: blank From / To Year-Month is saved as blank (NULL), never 0; the Scrap Name is unique
    after ignoring spaces and hyphens; a newly chosen Tax ID must be active and effective today and a
    newly chosen HSN must be active; the ID is numbered under an application lock.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ScrapType_Add', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapType_Add AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapType_Add
    @DivCode     VARCHAR(5),
    @Description VARCHAR(100),
    @Uom         VARCHAR(10),
    @Rate        DECIMAL(13, 2) = 0,
    @TaxCode     VARCHAR(10)    = NULL,
    @FromYearMon INT            = NULL,
    @ToYearMon   INT            = NULL,
    @Hsn         VARCHAR(20),
    @UserId      VARCHAR(5)     = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode     = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @Description = UPPER(LTRIM(RTRIM(ISNULL(@Description, ''))));
    SET @Uom         = UPPER(LTRIM(RTRIM(ISNULL(@Uom, ''))));
    SET @Rate        = ISNULL(@Rate, 0);
    SET @TaxCode     = NULLIF(NULLIF(UPPER(LTRIM(RTRIM(@TaxCode))), ''), '0');
    SET @FromYearMon = NULLIF(@FromYearMon, 0);
    SET @ToYearMon   = NULLIF(@ToYearMon, 0);
    SET @Hsn         = LTRIM(RTRIM(ISNULL(@Hsn, '')));

    IF @DivCode = ''               BEGIN RAISERROR('Division is required.', 16, 1); RETURN; END;
    IF @Description = ''           BEGIN RAISERROR('Scrap Name is required.', 16, 1); RETURN; END;
    IF LEN(@Description) > 50      BEGIN RAISERROR('Scrap Name cannot exceed 50 characters.', 16, 1); RETURN; END;
    IF @Uom = ''                   BEGIN RAISERROR('UOM is required.', 16, 1); RETURN; END;
    IF NOT EXISTS (SELECT 1 FROM dbo.IN_UNIT WHERE UNITCODE = @Uom)
                                   BEGIN RAISERROR('Invalid UOM.', 16, 1); RETURN; END;
    IF @Rate < 0                   BEGIN RAISERROR('Rate cannot be negative.', 16, 1); RETURN; END;
    IF @TaxCode IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.ig_tax
                   WHERE TAX_CODE = @TaxCode AND ISNULL(TAXSTATUS, 'N') = 'Y'
                     AND (efffromdt IS NULL OR efffromdt < DATEADD(DAY, 1, CAST(CAST(GETDATE() AS DATE) AS DATETIME)))
                     AND (efftodate IS NULL OR efftodate >= CAST(CAST(GETDATE() AS DATE) AS DATETIME)))
                                   BEGIN RAISERROR('Invalid Tax ID. Only an active Tax ID effective today can be used.', 16, 1); RETURN; END;
    IF @FromYearMon IS NOT NULL AND (@FromYearMon NOT BETWEEN 190001 AND 299912 OR @FromYearMon % 100 NOT BETWEEN 1 AND 12)
                                   BEGIN RAISERROR('From Year-Month must be in YYYYMM format.', 16, 1); RETURN; END;
    IF @ToYearMon IS NOT NULL AND (@ToYearMon NOT BETWEEN 190001 AND 299912 OR @ToYearMon % 100 NOT BETWEEN 1 AND 12)
                                   BEGIN RAISERROR('To Year-Month must be in YYYYMM format.', 16, 1); RETURN; END;
    IF @ToYearMon < @FromYearMon
                                   BEGIN RAISERROR('To Year-Month cannot be before From Year-Month.', 16, 1); RETURN; END;
    IF @Hsn = ''                   BEGIN RAISERROR('HSN ID is required.', 16, 1); RETURN; END;
    IF LEN(@Hsn) NOT IN (6, 8)     BEGIN RAISERROR('HSN ID should be 6 or 8 digits.', 16, 1); RETURN; END;
    IF NOT EXISTS (SELECT 1 FROM dbo.ig_hsncode WHERE RTRIM(code) = @Hsn)
        BEGIN RAISERROR('Please check the HSN ID. The entered ID does not exist in the HSN Setup.', 16, 1); RETURN; END;
    IF NOT EXISTS (SELECT 1 FROM dbo.ig_hsncode WHERE RTRIM(code) = @Hsn AND ISNULL(Active, 'N') = 'Y')
        BEGIN RAISERROR('The HSN ID is not active in the HSN Setup.', 16, 1); RETURN; END;

    DECLARE @Code VARCHAR(10), @SameAs VARCHAR(10);

    BEGIN TRY
        BEGIN TRANSACTION;

        DECLARE @Lock INT;
        EXEC @Lock = sp_getapplock @Resource = 'SCRAPSALES_SCRAPTYPE_ID', @LockMode = 'Exclusive', @LockOwner = 'Transaction', @LockTimeout = 15000;
        IF @Lock < 0 RAISERROR('Another user is saving now. Please try again.', 16, 1);

        -- Unique name, ignoring spaces and hyphens ("SCRAP- GREEN TAPE" = "SCRAP - GREEN TAPE").
        SELECT TOP 1 @SameAs = scrtyp FROM dbo.ig_scraptype
        WHERE divcode = @DivCode AND REPLACE(REPLACE(UPPER(RTRIM(scrdesc)), ' ', ''), '-', '') = REPLACE(REPLACE(UPPER(RTRIM(@Description)), ' ', ''), '-', '');
        IF @SameAs IS NOT NULL RAISERROR('Scrap Name already exists as Scrap Type %s.', 16, 1, @SameAs);

        -- Same numbering as the VB (S + 5 digits per division); the lock above keeps two saves apart.
        DECLARE @Next INT;
        SELECT @Next = ISNULL(MAX(CASE WHEN SUBSTRING(scrtyp, 2, 5) NOT LIKE '%[^0-9]%' AND LEN(scrtyp) > 1
                                       THEN CAST(SUBSTRING(scrtyp, 2, 5) AS INT) END), 0) + 1
        FROM dbo.ig_scraptype
        WHERE divcode = @DivCode;

        SET @Code = 'S' + RIGHT('00000' + CAST(@Next AS VARCHAR(10)), 5);

        INSERT INTO dbo.ig_scraptype (divcode, scrtyp, scrdesc, uom, scrate, tax, from_yearmon, to_yearmon, HSN)
        VALUES (@DivCode, @Code, @Description, @Uom, @Rate, ISNULL(@TaxCode, '0'), @FromYearMon, @ToYearMon, @Hsn);

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;

    SELECT @Code AS Code;
END
GO
