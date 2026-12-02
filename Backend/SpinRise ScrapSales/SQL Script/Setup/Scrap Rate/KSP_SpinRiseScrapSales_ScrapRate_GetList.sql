/*
    KSP_SpinRiseScrapSales_ScrapRate_GetList
    Scrap Sales > Setup > Scrap Rate (legacy VB6 srate.frm, ModuleMenu srrate, module 15).
    Table dbo.IG_SCRAPRATE - one set per division; key divcode + scrtyp + from_yearmon + to_yearmon.
    Needs IG_SCRAPRATE.Gst_ID - run 00_ig_scraprate_Add_Gst_ID.sql first.

    Replaces the VB inline list:
      SELECT A.DIVCODE, A.SCRTYP, b.SCRDESC, b.uom, a.rate, A.FROM_YEARMON, A.TO_YEARMON, A.ST_PER, ...
      FROM IG_SCRAPRATE A, ig_scraptype B WHERE A.SCRTYP = B.SCRTYP AND A.DIVCODE = B.DIVCODE AND A.DIVCODE = '<division>'
    (the VB's query mode showed only rates ending after the year start; the list here shows every
    rate of the division, newest first, and the screen's search narrows it).
    @ScrapType / @FromYearMon / @ToYearMon narrow to one row.

    Test:  EXEC KSP_SpinRiseScrapSales_ScrapRate_GetList @DivCode = '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_ScrapRate_GetList', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapRate_GetList AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_ScrapRate_GetList
    @DivCode     VARCHAR(5),
    @ScrapType   VARCHAR(10) = NULL,
    @FromYearMon INT         = NULL,
    @ToYearMon   INT         = NULL
AS
BEGIN
    SET NOCOUNT ON;

    SET @DivCode   = LTRIM(RTRIM(ISNULL(@DivCode, '')));
    SET @ScrapType = NULLIF(UPPER(LTRIM(RTRIM(@ScrapType))), '');

    SELECT
        RTRIM(a.scrtyp)                         AS ScrapType,
        RTRIM(ISNULL(b.scrdesc, ''))            AS ScrapName,
        RTRIM(ISNULL(b.uom, ''))                AS Uom,
        CAST(a.from_yearmon AS INT)             AS FromYearMon,
        CAST(a.to_yearmon AS INT)               AS ToYearMon,
        ISNULL(a.rate, 0)                       AS Rate,
        RTRIM(ISNULL(a.Gst_ID, ''))             AS GstId,
        RTRIM(ISNULL(t.DESCRIPTION, ''))        AS GstName,
        ISNULL(a.st_per, 0)                     AS StPer,
        RTRIM(ISNULL(NULLIF(a.tax_incl, ' '), 'N')) AS TaxIncl,
        ISNULL(a.sc_per, 0)                     AS ScPer,
        ISNULL(a.bed_per, 0)                    AS BedPer,
        ISNULL(a.it_per, 0)                     AS ItPer,
        ISNULL(a.itsc_per, 0)                   AS ItscPer,
        ISNULL(a.edu_cessper, 0)                AS EduCessPer,
        ISNULL(a.cess_per, 0)                   AS CessPer,
        ISNULL(a.HSC_CESSPER, 0)                AS HscCessPer,
        ISNULL(a.TCS_per, 0)                    AS TcsPer,
        ISNULL(a.ECONTCS_per, 0)                AS EConTcsPer,
        ISNULL(a.HSONTCS_per, 0)                AS HsOnTcsPer
    FROM dbo.IG_SCRAPRATE a
    LEFT JOIN dbo.ig_scraptype b ON b.scrtyp = a.scrtyp AND b.divcode = a.divcode
    LEFT JOIN dbo.ig_tax t       ON t.TAX_CODE = a.Gst_ID
    WHERE a.divcode = @DivCode
      AND (@ScrapType IS NULL OR a.scrtyp = @ScrapType)
      AND (@FromYearMon IS NULL OR a.from_yearmon = @FromYearMon)
      AND (@ToYearMon IS NULL OR a.to_yearmon = @ToYearMon)
    ORDER BY a.from_yearmon DESC, a.scrtyp;
END
GO
