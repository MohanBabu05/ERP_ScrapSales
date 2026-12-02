/*
    Ksp_ScrapRateSetup
    Print source of the Scrap Rate Setup screen's Print button: Crystal report
    CrystalReportService\Reports\ScrapSales\Setup\ScrapRateSetupReport.rpt (the VB designer Cry_ScrapRate_Setup.Dsr
    that srate.frm prints through clsCrystal), parameter @Divcode = logged-in division.
    The report is bound to this procedure BY NAME and reads exactly these columns, so the legacy
    name and column list are kept as they are.

    Source: the legacy procedure from the SKS / Kartya / SCMDemo databases (identical on all three) (missing on JAT, checked 27-Nov-2026).
    On a database that already has the legacy procedure, running this replaces it with the same
    columns.

    Test (read-only):  EXEC dbo.Ksp_ScrapRateSetup '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.Ksp_ScrapRateSetup', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.Ksp_ScrapRateSetup AS RETURN 0;');
GO

ALTER PROCEDURE dbo.Ksp_ScrapRateSetup
    @Divcode VARCHAR(3)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        a.Scrtyp, a.Scrdesc, a.Uom, a.Hsn, b.Rate, b.st_per AS TaxPer, b.sc_per, b.bed_per, b.it_per, b.itsc_per,
        b.EDU_CESSPER, b.Cess_per,
        'Scrap Rate Listing' AS Tit, p.div_printname AS DivName, p.div_unitname AS UnitName
    FROM dbo.ig_scraptype a
    INNER JOIN dbo.ig_scraprate b ON a.scrtyp = b.scrtyp AND a.divcode = b.divcode
    LEFT JOIN dbo.pp_divmas p ON a.divcode = p.divcode
    WHERE a.divcode = @Divcode
    ORDER BY a.Scrtyp, b.from_yearmon;
END
GO
