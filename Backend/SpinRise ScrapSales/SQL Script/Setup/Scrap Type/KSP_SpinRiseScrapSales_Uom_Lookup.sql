/*
    KSP_SpinRiseScrapSales_Uom_Lookup
    Scrap Sales > Setup > Scrap Type - UOM dropdown.
    Table dbo.IN_UNIT - shared by every division.

    Replaces the VB lookup in State.frm: SELECT unitcode, unitname FROM in_unit
    (only active units are listed; IN_UNIT.Active is 'Y' / 'N').

    Test:  EXEC KSP_SpinRiseScrapSales_Uom_Lookup

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Uom_Lookup', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Uom_Lookup AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Uom_Lookup
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        RTRIM(u.UNITCODE)              AS Code,
        RTRIM(ISNULL(u.UNITNAME, ''))  AS Name
    FROM dbo.IN_UNIT u
    WHERE ISNULL(u.Active, 'Y') = 'Y'
    ORDER BY u.UNITCODE;
END
GO
