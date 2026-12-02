/*
    Ksp_CexUInvType
    Print source of the Invoice Group Setup screen's Print button: Crystal report
    CrystalReportService\Reports\ScrapSales\Setup\InvoiceGroupSetupReport.rpt (the VB designer Cry_CexInvoiceType_Setup.Dsr
    that cexInvType.frm prints through clsCrystal), parameter @Divcode = logged-in division.
    The report is bound to this procedure BY NAME and reads exactly these columns, so the legacy
    name and column list are kept as they are.

    Source: the legacy procedure from the SCMDemo database (SKS / Kartya hard-code division '01') (missing on JAT, checked 27-Nov-2026).
    Uses @Divcode (the SKS / Kartya copies filter on a literal '01').
    On a database that already has the legacy procedure, running this replaces it with the same
    columns and the division filter.

    Test (read-only):  EXEC dbo.Ksp_CexUInvType '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.Ksp_CexUInvType', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.Ksp_CexUInvType AS RETURN 0;');
GO

ALTER PROCEDURE dbo.Ksp_CexUInvType
    @Divcode VARCHAR(3)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        a.Cex_invtype, a.description,
        CASE a.product_cat WHEN 'c' THEN 'Cotton Yarn' WHEN 'n' THEN 'NSCY Yarn' WHEN 's' THEN 'CSY Yarn' ELSE 'Any' END AS Product_cat,
        b.div_printname, b.div_unitname, 'CEX Invoice Type Listing' AS Title
    FROM dbo.ig_cexinvtype a
    INNER JOIN dbo.pp_divmas b ON a.divcode = b.divcode
    WHERE a.divcode = @Divcode
    ORDER BY a.Cex_invtype;
END
GO
