/*
    KSP_SpinRiseScrapSales_ScrapRate_Save
    Scrap Sales > Setup > Scrap Rate (legacy VB6 srate.frm, ModuleMenu srrate, module 15).
    Table dbo.IG_SCRAPRATE - one set per division; key divcode + scrtyp + from_yearmon + to_yearmon.
    Needs IG_SCRAPRATE.Gst_ID - run 00_ig_scraprate_Add_Gst_ID.sql first.

    One procedure for Add (@IsNew = 1) and Modify (@IsNew = 0) - both write the same columns.
    Replaces the VB inline save:
      duplicate : select 'X' from IG_SCRAPRATE where SCRTYP, divcode, FROM_YEARMON, TO_YEARMON
                  -> "This record Already Defined"
      add       : insert into IG_SCRAPRATE(divcode, scrtyp, rate, from_yearmon, to_yearmon, st_per, sc_per,
                  bed_per, it_per, itsc_per, TAX_INCL, EDU_CESSPER, cess_per, HSC_CESSPER, TCS_per,
                  ECONTCS_per, HSONTCS_per, Gst_ID)
      modify    : UPDATE IG_SCRAPRATE SET rate, percentages, tax_incl, Gst_ID WHERE divcode, scrtyp,
                  from_yearmon, to_yearmon (the key is locked on Modify)
      GST       : Select st_per, TAX_CODE from IG_TAX where TAX_CODE = '<GST ID>' AND taxstatus = 'Y'
                  -> st_per is copied from the chosen GST ID
    Rules from VB: Scrap Type (of the division), Rate, From / To Year-Month (YYYYMM, 6 digits,
    month 1 - 12) and GST ID are required; To is not before From.

    Test (writes a row):  EXEC KSP_SpinRiseScrapSales_ScrapRate_Save @IsNew=1, @DivCode='01', @ScrapType='S00001',
                              @FromYearMon=202704, @ToYearMon=202803, @Rate=10, @GstId='<tax>', @TaxIncl='N'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 27-Nov-2026: a period that overlaps another period of the same Scrap Type is refused (not only the
    identical period); the GST ID must be active and effective today when it is chosen; Modify of an
    old rate with a blank GST ID may keep it blank and keeps its GST %; a TCS % needs a TCS A/c on a
    scrap Invoice Type of the division.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ScrapRate_Save', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapRate_Save AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapRate_Save
    @IsNew       BIT,
    @DivCode     VARCHAR(5),
    @ScrapType   VARCHAR(10),
    @FromYearMon INT,
    @ToYearMon   INT,
    @Rate        DECIMAL(11, 2),
    @GstId       VARCHAR(10),
    @TaxIncl     VARCHAR(5)    = 'N',
    @ScPer       DECIMAL(5, 2) = 0,
    @BedPer      DECIMAL(5, 2) = 0,
    @ItPer       DECIMAL(5, 2) = 0,
    @ItscPer     DECIMAL(5, 2) = 0,
    @EduCessPer  DECIMAL(5, 2) = 0,
    @CessPer     DECIMAL(5, 0) = 0,
    @HscCessPer  DECIMAL(5, 2) = 0,
    @TcsPer      DECIMAL(5, 2) = 0,
    @EConTcsPer  DECIMAL(5, 2) = 0,
    @HsOnTcsPer  DECIMAL(5, 2) = 0,
    @UserId      VARCHAR(5)    = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode   = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @ScrapType = UPPER(LTRIM(RTRIM(ISNULL(@ScrapType, ''))));
    SET @GstId     = UPPER(LTRIM(RTRIM(ISNULL(@GstId, ''))));
    SET @TaxIncl   = UPPER(LTRIM(RTRIM(ISNULL(@TaxIncl, 'N'))));

    DECLARE @Exists BIT = CASE WHEN EXISTS (SELECT 1 FROM dbo.IG_SCRAPRATE
                                            WHERE divcode = @DivCode AND scrtyp = @ScrapType
                                              AND from_yearmon = @FromYearMon AND to_yearmon = @ToYearMon)
                               THEN 1 ELSE 0 END;

    IF @IsNew = 0 AND @Exists = 0  BEGIN RAISERROR('Scrap Rate not found.', 16, 1); RETURN; END;

    IF @ScrapType = ''             BEGIN RAISERROR('Scrap Type is required.', 16, 1); RETURN; END;
    IF NOT EXISTS (SELECT 1 FROM dbo.ig_scraptype WHERE divcode = @DivCode AND scrtyp = @ScrapType)
                                   BEGIN RAISERROR('Invalid Scrap Type.', 16, 1); RETURN; END;
    IF @FromYearMon IS NULL OR @FromYearMon NOT BETWEEN 190001 AND 299912 OR @FromYearMon % 100 NOT BETWEEN 1 AND 12
                                   BEGIN RAISERROR('From Year-Month must be in YYYYMM format.', 16, 1); RETURN; END;
    IF @ToYearMon IS NULL OR @ToYearMon NOT BETWEEN 190001 AND 299912 OR @ToYearMon % 100 NOT BETWEEN 1 AND 12
                                   BEGIN RAISERROR('To Year-Month must be in YYYYMM format.', 16, 1); RETURN; END;
    IF @ToYearMon < @FromYearMon   BEGIN RAISERROR('To Year-Month cannot be before From Year-Month.', 16, 1); RETURN; END;
    IF ISNULL(@Rate, 0) <= 0       BEGIN RAISERROR('Rate is required.', 16, 1); RETURN; END;
    IF @TaxIncl NOT IN ('Y', 'N')  BEGIN RAISERROR('Tax Inclusive is required.', 16, 1); RETURN; END;
    -- The stored GST ID and GST % of the row being modified.
    DECLARE @OldGstId VARCHAR(10), @OldStPer DECIMAL(5, 2);
    IF @IsNew = 0
        SELECT TOP 1 @OldGstId = UPPER(LTRIM(RTRIM(ISNULL(Gst_ID, '')))), @OldStPer = st_per
        FROM dbo.IG_SCRAPRATE
        WHERE divcode = @DivCode AND scrtyp = @ScrapType AND from_yearmon = @FromYearMon AND to_yearmon = @ToYearMon;

    DECLARE @StPer DECIMAL(5, 2);

    IF @GstId = '' AND @IsNew = 0 AND @OldGstId = ''
        SET @StPer = @OldStPer;                      -- old rate without a GST ID: keep its GST %
    ELSE
    BEGIN
        IF @GstId = ''             BEGIN RAISERROR('GST ID is required.', 16, 1); RETURN; END;

        -- Active and effective today; an unchanged GST ID that has since lapsed keeps the stored GST %.
        SELECT @StPer = ST_PER FROM dbo.ig_tax
        WHERE TAX_CODE = @GstId AND ISNULL(TAXSTATUS, 'N') = 'Y'
          AND (efffromdt IS NULL OR efffromdt < DATEADD(DAY, 1, CAST(CAST(GETDATE() AS DATE) AS DATETIME)))
          AND (efftodate IS NULL OR efftodate >= CAST(CAST(GETDATE() AS DATE) AS DATETIME));
        IF @StPer IS NULL AND @IsNew = 0 AND @GstId = @OldGstId SET @StPer = @OldStPer;
        IF @StPer IS NULL          BEGIN RAISERROR('Invalid GST ID. Only an active GST ID effective today can be used.', 16, 1); RETURN; END;
    END;

    IF ISNULL(@TcsPer, 0) > 0
       AND NOT EXISTS (SELECT 1 FROM dbo.IG_INVTYPE t
                       WHERE t.DIVCODE = @DivCode AND LTRIM(RTRIM(ISNULL(t.TCS_AC, ''))) <> ''
                         AND (t.DESCRIPTION LIKE '%SCRAP%'
                              OR EXISTS (SELECT 1 FROM dbo.ig_winvhd h WHERE h.DIVCODE = t.DIVCODE AND h.INV_TYPE = t.INV_TYPE)))
                                   BEGIN RAISERROR('TCS A/c is required for TCS. Set the TCS A/c in the scrap Invoice Type first.', 16, 1); RETURN; END;

    IF ISNULL(@ScPer, 0) < 0 OR ISNULL(@BedPer, 0) < 0 OR ISNULL(@ItPer, 0) < 0 OR ISNULL(@ItscPer, 0) < 0
       OR ISNULL(@EduCessPer, 0) < 0 OR ISNULL(@CessPer, 0) < 0 OR ISNULL(@HscCessPer, 0) < 0
       OR ISNULL(@TcsPer, 0) < 0 OR ISNULL(@EConTcsPer, 0) < 0 OR ISNULL(@HsOnTcsPer, 0) < 0
                                   BEGIN RAISERROR('Percentages cannot be negative.', 16, 1); RETURN; END;

    BEGIN TRY
    BEGIN TRANSACTION;

        DECLARE @Lock INT;
        EXEC @Lock = sp_getapplock @Resource = 'SCRAPSALES_SCRAPRATE', @LockMode = 'Exclusive', @LockOwner = 'Transaction', @LockTimeout = 15000;
        IF @Lock < 0 RAISERROR('Another user is saving now. Please try again.', 16, 1);

    IF @IsNew = 1
    BEGIN
        IF EXISTS (SELECT 1 FROM dbo.IG_SCRAPRATE
                   WHERE divcode = @DivCode AND scrtyp = @ScrapType AND from_yearmon = @FromYearMon AND to_yearmon = @ToYearMon)
            RAISERROR('This Scrap Rate is already defined.', 16, 1);

        DECLARE @OverFrom INT, @OverTo INT;
        SELECT TOP 1 @OverFrom = from_yearmon, @OverTo = to_yearmon
        FROM dbo.IG_SCRAPRATE
        WHERE divcode = @DivCode AND scrtyp = @ScrapType
          AND from_yearmon <= @ToYearMon AND to_yearmon >= @FromYearMon
        ORDER BY from_yearmon;
        IF @OverFrom IS NOT NULL
            RAISERROR('This period overlaps the Scrap Rate %d - %d of the same Scrap Type.', 16, 1, @OverFrom, @OverTo);

        INSERT INTO dbo.IG_SCRAPRATE
            (divcode, scrtyp, rate, from_yearmon, to_yearmon, st_per, sc_per, bed_per, it_per, itsc_per,
             tax_incl, edu_cessper, cess_per, HSC_CESSPER, TCS_per, ECONTCS_per, HSONTCS_per, Gst_ID)
        VALUES
            (@DivCode, @ScrapType, @Rate, @FromYearMon, @ToYearMon, @StPer, ISNULL(@ScPer, 0), ISNULL(@BedPer, 0),
             ISNULL(@ItPer, 0), ISNULL(@ItscPer, 0), @TaxIncl, ISNULL(@EduCessPer, 0), ISNULL(@CessPer, 0),
             ISNULL(@HscCessPer, 0), ISNULL(@TcsPer, 0), ISNULL(@EConTcsPer, 0), ISNULL(@HsOnTcsPer, 0), @GstId);
    END
    ELSE
    BEGIN
        UPDATE dbo.IG_SCRAPRATE
           SET rate        = @Rate,
               st_per      = @StPer,
               sc_per      = ISNULL(@ScPer, 0),
               bed_per     = ISNULL(@BedPer, 0),
               it_per      = ISNULL(@ItPer, 0),
               itsc_per    = ISNULL(@ItscPer, 0),
               tax_incl    = @TaxIncl,
               edu_cessper = ISNULL(@EduCessPer, 0),
               cess_per    = ISNULL(@CessPer, 0),
               HSC_CESSPER = ISNULL(@HscCessPer, 0),
               TCS_per     = ISNULL(@TcsPer, 0),
               ECONTCS_per = ISNULL(@EConTcsPer, 0),
               HSONTCS_per = ISNULL(@HsOnTcsPer, 0),
               Gst_ID      = @GstId
         WHERE divcode = @DivCode AND scrtyp = @ScrapType
           AND from_yearmon = @FromYearMon AND to_yearmon = @ToYearMon;
    END;

    COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;
END
GO
