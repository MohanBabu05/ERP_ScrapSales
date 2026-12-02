/*
    KSP_SpinRiseScrapSales_GstState_Lookup
    Scrap Sales > Setup > Delivery Address - GST State dropdown.

    Replaces the VB lookup: select name as statename from ig_state where gststatecode = '<code>'
    - one row per GST state code (the first state when a code repeats), active states only.

    Test:  EXEC KSP_SpinRiseScrapSales_GstState_Lookup

    Re-runnable: creates a stub only when the procedure is missing, then ALTERs it.
*/
IF OBJECT_ID('dbo.KSP_SpinRiseScrapSales_GstState_Lookup', 'P') IS NULL
    EXEC ('CREATE PROCEDURE dbo.KSP_SpinRiseScrapSales_GstState_Lookup AS RETURN 0;');
GO

ALTER PROCEDURE dbo.KSP_SpinRiseScrapSales_GstState_Lookup
AS
BEGIN
    SET NOCOUNT ON;

    SELECT x.Code, x.Name
    FROM (SELECT RTRIM(s.gststatecode) AS Code,
                 RTRIM(ISNULL(s.NAME, '')) AS Name,
                 ROW_NUMBER() OVER (PARTITION BY s.gststatecode ORDER BY s.STATE_CODE) AS rn
            FROM dbo.IG_STATE s
           WHERE ISNULL(s.gststatecode, '') <> ''
             AND ISNULL(s.active, 'Y') = 'Y') x
    WHERE x.rn = 1
    ORDER BY x.Code;
END
GO
