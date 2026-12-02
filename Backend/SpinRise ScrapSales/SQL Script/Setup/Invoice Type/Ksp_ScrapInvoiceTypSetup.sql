/*
    Ksp_ScrapInvoiceTypSetup
    Print source of the Invoice Type Setup screen's Print button: Crystal report
    CrystalReportService\Reports\ScrapSales\Setup\InvoiceTypeSetupReport.rpt (the VB designer Cry_ScrapInvoiceTyp_Setup.Dsr
    that InvType.frm prints through clsCrystal), parameter @Divcode = logged-in division.
    The report is bound to this procedure BY NAME and reads exactly these columns, so the legacy
    name and column list are kept as they are.

    Source: the legacy procedure from the SCMDemo database (SKS / Kartya hard-code division '01') (missing on JAT, checked 27-Nov-2026).
    Uses @Divcode (the SKS / Kartya copies filter on a literal '01').
    On a database that already has the legacy procedure, running this replaces it with the same
    columns and the division filter.

    Test (read-only):  EXEC dbo.Ksp_ScrapInvoiceTypSetup '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.Ksp_ScrapInvoiceTypSetup', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.Ksp_ScrapInvoiceTypSetup AS RETURN 0;');
GO

ALTER PROCEDURE dbo.Ksp_ScrapInvoiceTypSetup
    @Divcode VARCHAR(3)
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        a.inv_type, a.description,
        ISNULL(a.cex_ref_cy, '') AS cex_ref_cy, ISNULL(a.cex_ref_csy, '') AS cex_ref_csy, ISNULL(a.cex_ref_ncsy, ' ') AS cex_ref_ncsy,
        CASE a.inv_cat WHEN 'D' THEN 'Domestic' WHEN 'E' THEN 'Export' WHEN 'C' THEN 'Consignment' WHEN 'T' THEN 'Depot'
                       WHEN 'P' THEN 'Process' WHEN 'J' THEN 'Conversion' END AS inv_cat,
        CASE a.final_invoice WHEN 'Y' THEN 'Yes' WHEN 'N' THEN 'No' END AS final_invoice,
        CASE a.fa_transfer   WHEN 'Y' THEN 'Yes' WHEN 'N' THEN 'No' END AS fa_transfer,
        CASE a.duty          WHEN 'Y' THEN 'Yes' WHEN 'N' THEN 'No' END AS duty,
        CASE a.cess          WHEN 'Y' THEN 'Yes' WHEN 'N' THEN 'No' END AS cess,
        CASE a.charity       WHEN 'Y' THEN 'Yes' WHEN 'N' THEN 'No' END AS charity,
        CASE a.tax           WHEN 'Y' THEN 'Yes' WHEN 'N' THEN 'No' END AS Tax,
        ISNULL(a.tc_code, 0) AS tc_code, ISNULL(a.Docnogrp, 1) AS Docnogrp,
        ISNULL(a.CEXNoGrp, 0) AS CEXNoGrp, ISNULL(a.divgrp, '') AS divgrp, a.cexnogrp,
        'Invoice Type Listing' AS Tit, p.div_printname AS DivName, p.div_unitname AS UnitName
    FROM dbo.ig_invtype a
    LEFT JOIN dbo.pp_divmas p ON a.divcode = p.divcode
    WHERE a.divcode = @Divcode
    ORDER BY a.inv_type;
END
GO
