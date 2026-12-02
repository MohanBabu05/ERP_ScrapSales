/*
    Ksp_ScrapTypSetup
    Print source of the Scrap Type Setup screen's Print button: Crystal report
    CrystalReportService\Reports\ScrapSales\Setup\ScrapTypeSetupReport.rpt (the VB designer Cry_ScrapType_setup.Dsr
    that State.frm prints through clsCrystal), parameter @Divcode = logged-in division.
    The report is bound to this procedure BY NAME and reads exactly these columns, so the legacy
    name and column list are kept as they are.

    Source: the legacy procedure from the SKS / Kartya / SCMDemo databases (missing on JAT, checked 27-Nov-2026).
    Uses @Divcode (every legacy copy filters on a literal '01').
    On a database that already has the legacy procedure, running this replaces it with the same
    columns and the division filter.

    Test (read-only):  EXEC dbo.Ksp_ScrapTypSetup '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.Ksp_ScrapTypSetup', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.Ksp_ScrapTypSetup AS RETURN 0;');
GO

ALTER PROCEDURE dbo.Ksp_ScrapTypSetup
    @Divcode VARCHAR(3)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        a.Scrtyp, a.Scrdesc, a.Uom, a.Hsn,
        'Scrap Type Listing' AS Tit, p.div_printname AS DivName, p.div_unitname AS UnitName
    FROM dbo.ig_scraptype a
    LEFT JOIN dbo.pp_divmas p ON a.divcode = p.divcode
    WHERE a.divcode = @Divcode
    ORDER BY a.Scrtyp;
END
GO
