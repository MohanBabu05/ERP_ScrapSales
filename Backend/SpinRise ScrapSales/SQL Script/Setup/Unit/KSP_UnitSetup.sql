/*
    KSP_UnitSetup
    Print source of the Unit Setup screen's Print button: Crystal report
    CrystalReportService\Reports\ScrapSales\Setup\UnitSetupReport.rpt (the VB designer Cry_PackType.Dsr
    that Unit.frm prints through clsCrystal), parameter @Divcode = logged-in division.
    The report is bound to this procedure BY NAME and reads exactly these columns, so the legacy
    name and column list are kept as they are.

    Source: the legacy procedure from the SKS / Kartya databases (missing on JAT, checked 27-Nov-2026).
    On a database that already has the legacy procedure, running this replaces it with the same
    columns.

    Test (read-only):  EXEC dbo.KSP_UnitSetup '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_UnitSetup', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_UnitSetup AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_UnitSetup
    @Divcode VARCHAR(2)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        PACK_TYPE, DESCRIPTION,
        (SELECT DIV_PRINTNAME FROM dbo.PP_DIVMAS WHERE DIVCODE = @Divcode) AS DivName,
        (SELECT DIV_UNITNAME  FROM dbo.PP_DIVMAS WHERE DIVCODE = @Divcode) AS UnitName
    FROM dbo.ig_packtype
    ORDER BY PACK_TYPE;
END
GO
