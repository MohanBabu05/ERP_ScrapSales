/*
    KSP_SpinRiseScrapSales_Notify_Lookup
    Scrap Sales > Setup > Product Type — Notify dropdown (legacy VB6 Producttype.frm).
    Table dbo.ig_notify (shared by every division).

    Replaces the VB inline lookup:  Select Notify_code, Description from ig_notify
    Returns Code / Name, the shape every Scrap Sales lookup dropdown reads.

    Test:  EXEC KSP_SpinRiseScrapSales_Notify_Lookup

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_Notify_Lookup', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_Notify_Lookup AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_Notify_Lookup
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        RTRIM(n.NOTIFY_CODE)  AS Code,
        RTRIM(n.DESCRIPTION)  AS Name
    FROM dbo.ig_notify n
    ORDER BY n.NOTIFY_CODE;
END
GO
