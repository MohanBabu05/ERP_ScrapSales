/*
    KSP_SpinRiseScrapSales_ScrapType_Update
    Scrap Sales > Setup > Scrap Type (legacy VB6 State.frm, ModuleMenu srtype, module 15).
    Table dbo.ig_scraptype - one set per division.

    Replaces the VB inline Modify:
      update ig_scraptype set hsn, scrdesc, uom, scrate, tax, from_yearmon, to_yearmon
      where divcode = '<division>' and scrtyp = '<id>'
    (the VB wrote the From Year-Month into to_yearmon as well; each column gets its own value here).
    Same rules as KSP_SpinRiseScrapSales_ScrapType_Add; the ID is locked.

    Test (changes a row):  EXEC KSP_SpinRiseScrapSales_ScrapType_Update @DivCode='01', @Code='S00001',
                               @Description='SCRAP - CARTON BOX', @Uom='NOS', @Rate=0, @TaxCode=NULL,
                               @FromYearMon=0, @ToYearMon=0, @Hsn='48191010', @UserId='KSL'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: blank From / To Year-Month is saved as blank (NULL), never 0; the Scrap Name is unique
    after ignoring spaces and hyphens; a newly chosen Tax ID must be active and effective today and a
    newly chosen HSN must be active.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ScrapType_Update', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapType_Update AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapType_Update
    @DivCode     VARCHAR(5),
    @Code        VARCHAR(10),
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
    SET @Code        = UPPER(LTRIM(RTRIM(ISNULL(@Code, ''))));
    SET @Description = UPPER(LTRIM(RTRIM(ISNULL(@Description, ''))));
    SET @Uom         = UPPER(LTRIM(RTRIM(ISNULL(@Uom, ''))));
    SET @Rate        = ISNULL(@Rate, 0);
    SET @TaxCode     = NULLIF(NULLIF(UPPER(LTRIM(RTRIM(@TaxCode))), ''), '0');
    SET @FromYearMon = NULLIF(@FromYearMon, 0);
    SET @ToYearMon   = NULLIF(@ToYearMon, 0);
    SET @Hsn         = LTRIM(RTRIM(ISNULL(@Hsn, '')));

    IF NOT EXISTS (SELECT 1 FROM dbo.ig_scraptype WHERE divcode = @DivCode AND scrtyp = @Code)
    BEGIN RAISERROR('Scrap Type not found.', 16, 1); RETURN; END;

    IF @Description = ''           BEGIN RAISERROR('Scrap Name is required.', 16, 1); RETURN; END;
    IF LEN(@Description) > 50      BEGIN RAISERROR('Scrap Name cannot exceed 50 characters.', 16, 1); RETURN; END;
    IF @Uom = ''                   BEGIN RAISERROR('UOM is required.', 16, 1); RETURN; END;
    IF NOT EXISTS (SELECT 1 FROM dbo.IN_UNIT WHERE UNITCODE = @Uom)
                                   BEGIN RAISERROR('Invalid UOM.', 16, 1); RETURN; END;
    IF @Rate < 0                   BEGIN RAISERROR('Rate cannot be negative.', 16, 1); RETURN; END;
    -- What is stored now: an unchanged Tax ID, HSN or name is accepted as it is.
    DECLARE @OldTax VARCHAR(10), @OldHsn VARCHAR(20), @OldName VARCHAR(50);
    SELECT @OldTax = UPPER(RTRIM(ISNULL(tax, ''))), @OldHsn = RTRIM(ISNULL(HSN, '')), @OldName = scrdesc
    FROM dbo.ig_scraptype WHERE divcode = @DivCode AND scrtyp = @Code;

    IF @TaxCode IS NOT NULL AND @TaxCode <> @OldTax AND NOT EXISTS (SELECT 1 FROM dbo.ig_tax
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
    IF @Hsn <> @OldHsn AND NOT EXISTS (SELECT 1 FROM dbo.ig_hsncode WHERE RTRIM(code) = @Hsn AND ISNULL(Active, 'N') = 'Y')
        BEGIN RAISERROR('The HSN ID is not active in the HSN Setup.', 16, 1); RETURN; END;

    -- Unique name, ignoring spaces and hyphens; checked when the name is changed.
    DECLARE @SameAs VARCHAR(10);
    IF REPLACE(REPLACE(UPPER(RTRIM(@Description)), ' ', ''), '-', '') <> REPLACE(REPLACE(UPPER(RTRIM(@OldName)), ' ', ''), '-', '')
        SELECT TOP 1 @SameAs = scrtyp FROM dbo.ig_scraptype
        WHERE divcode = @DivCode AND scrtyp <> @Code AND REPLACE(REPLACE(UPPER(RTRIM(scrdesc)), ' ', ''), '-', '') = REPLACE(REPLACE(UPPER(RTRIM(@Description)), ' ', ''), '-', '');
    IF @SameAs IS NOT NULL BEGIN RAISERROR('Scrap Name already exists as Scrap Type %s.', 16, 1, @SameAs); RETURN; END;

    UPDATE dbo.ig_scraptype
       SET scrdesc      = @Description,
           uom          = @Uom,
           scrate       = @Rate,
           tax          = ISNULL(@TaxCode, '0'),
           from_yearmon = @FromYearMon,
           to_yearmon   = @ToYearMon,
           HSN          = @Hsn
     WHERE divcode = @DivCode AND scrtyp = @Code;
END
GO
