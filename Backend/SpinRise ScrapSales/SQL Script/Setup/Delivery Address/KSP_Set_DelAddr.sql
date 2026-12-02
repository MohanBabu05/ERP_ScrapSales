/*
    KSP_Set_DelAddr
    Print source of the Delivery Address Setup screen's Print button: Crystal report
    CrystalReportService\Reports\ScrapSales\Setup\DeliveryAddressSetupReport.rpt (the VB designer Cry_Set_DelAddr.Dsr
    that Deladd.frm prints through clsCrystal), parameter @divcode = logged-in division.
    The report is bound to this procedure BY NAME and reads exactly these columns, so the legacy
    name and column list are kept as they are.

    Source: the legacy procedure from the SKS / Kartya databases (missing on JAT, checked 27-Nov-2026).
    On a database that already has the legacy procedure, running this replaces it with the same
    columns.

    Test (read-only):  EXEC dbo.KSP_Set_DelAddr '01'

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.

    Change 28-Nov-2026: the list prints only the addresses of scrap customers (MasterLen.PTYPE_SCRAP).
*/
IF OBJECT_ID('dbo.KSP_Set_DelAddr', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_Set_DelAddr AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_Set_DelAddr
    @divcode VARCHAR(2)
AS
BEGIN
    SET NOCOUNT ON;

    -- ig_deladd is shared by every division; @divcode only picks the heading (division name).
    SELECT
        a.SLCODE, a.SLNAME, a.CNAME, a.ADD1, a.ADD2, a.ADD3, a.CITY, a.PIN, a.delcode, a.TINNo, a.CSTNo, a.Phone,
        a.gstinno, a.gststatecode, p.DIV_PRINTNAME, p.DIV_UNITNAME
    FROM dbo.ig_DELADD a
    INNER JOIN dbo.PP_DIVMAS p ON p.DIVCODE = @divcode
    WHERE EXISTS (SELECT 1 FROM dbo.MasterLen m
                  WHERE CHARINDEX(',' + LEFT(a.SLCODE, 2) + ',', ',' + REPLACE(ISNULL(m.PTYPE_SCRAP, ''), ' ', '') + ',') > 0)
    ORDER BY a.SLCODE, a.delcode;
END
GO
